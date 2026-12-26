/**
 * 수업·분반 조회(lookup) · 시간표 확인(schedule) 오류 상황 회귀 테스트.
 * (1.61.0: 탐침 보고서 /probe-reports/lookup.md 항목을 고친 뒤 기대값으로 바꿈.
 *  '결정 대기'라고 적은 것은 관리자 결정 전 현재 동작을 기록한다.)
 */
import { IStudent } from './classify';
import { blockFromRoom, buildTimetable, compareCourse, courseLabel, sameTeacher, searchStudents, searchStudentsAll, splitTeachers, teacherText } from './timetable';
import { blockSummary, classBlockMatrix, classSpread, courseGrid, subjectSummary } from './courseStats';
import { busyBySlot, dayNames, personRow, freeTeachers, isEmptyMark, parseClassName, parseClassSlot, parseGrid, parseSchedule, parseTeacherSlot, roomToClass, slotTexts, todayIndex } from './schedule';
import { subjectOf, subjectTree } from './subjects';
import { ITeacher } from './teachers';

type R = (string | number)[][];

const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
const crow = (g: number, b: string, sec: number, subj: string, teacher: string, room: string, course: string): (string | number)[] => [g, b, sec, subj, '', teacher, 0, '', '', room, course, subj];
const erow = (g: number, c: number, n: number, name: string, course: string, room: string): (string | number)[] => [2026, 2, `${g}학년`, `${c}반`, n, name, '', course, room];
const courseSheet = (rows: R, head: string[] = CH): R => [['학년도', 2026], ['학기', 2], [], head, ...rows];
const enrollSheet = (rows: R, head: string[] = EH): R => [['편성 학생'], head, ...rows];
const noRoster: IStudent[] = [];

describe('lookup: 시간표 엑셀 서식·데이터 이상', () => {
  it('L01 같은 강의실·같은 개설과목이 두 줄(교사만 다름: 공동 수업/합반)이면 교사를 합친다', () => {
    const tt = buildTimetable(
      courseSheet([crow(2, 'A', 1, '체육', '김라상', '체육관', '체육(2)'), crow(2, 'A', 1, '체육', '박철수', '체육관', '체육(2)')]),
      enrollSheet([erow(2, 1, 1, '홍길동', '체육(2)', '체육관')]),
      noRoster
    );
    expect(tt.courses.length).toBe(1);
    expect(tt.courses[0].teacher).toBe('김라상, 박철수');
    expect(sameTeacher(tt.courses[0].teacher, '박철수')).toBe(true);
    expect(tt.courses[0].students.length).toBe(1);
  });

  it('L02 학생편성현황 머리글이 "성명" 대신 "이름"이어도 읽는다', () => {
    const head = EH.map((h) => (h === '성명' ? '이름' : h));
    expect(() => buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)')]), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A')], head), noRoster)).not.toThrow();
  });

  it('L03 이동반 편성 머리글이 "교사" 대신 "담당 교사"여도 읽는다', () => {
    const head = CH.map((h) => (h === '교사' ? '담당 교사' : h));
    expect(() => buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)')], head), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A')]), noRoster)).not.toThrow();
  });

  it('L04 학생편성현황에서 학년 열 이름이 달라지면(예: "구분") 학생 0명으로 넘어가지 않고 어떤 열이 없는지 알린다', () => {
    const head = EH.map((h) => (h === '계열/학년/학과' ? '구분' : h));
    expect(() =>
      buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)')]), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A')], head), noRoster)
    ).toThrow(/학년·반·번호·성명을 읽지 못했습니다.*계열\/학년\/학과/);
    // 수강 줄이 아예 없는 시트는 오류 아님
    expect(() => buildTimetable(courseSheet([]), enrollSheet([], head), noRoster)).not.toThrow();
  });

  it('L05 같은 반·번호에 다른 이름 두 줄: 한 학생으로 합쳐지는 건 그대로(결정 대기), 대신 경고를 남긴다', () => {
    const tt = buildTimetable(
      courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)'), crow(2, 'B', 1, '물리', '박물리', '탐B', '물리(3)')]),
      enrollSheet([erow(2, 1, 3, '홍길동', '경제(3)', '탐A'), erow(2, 1, 3, '박철수', '물리(3)', '탐B')]),
      noRoster
    );
    const hong = tt.students.find((s) => s.name === '홍길동')!;
    expect(hong.courses.length).toBe(2); // 결정 대기: 합쳐 보임
    expect(tt.warnings.length).toBe(1);
    expect(tt.warnings[0]).toContain('20103(홍길동·박철수)');
  });

  it('L06 편성표와 학생편성현황의 과목 표기가 공백만 달라도("문학 (3)" vs "문학(3)") 같은 수업으로 맞춘다', () => {
    const tt = buildTimetable(
      courseSheet([crow(2, '공통', 1, '문학', '박국어', '1(2학년 1반)', '문학(3)'), crow(2, '공통', 1, '미술', '고바상', '1(2학년 1반)', '미술(2)')]),
      enrollSheet([erow(2, 1, 1, '홍길동', '문학 (3)', '1(2학년 1반)'), erow(2, 1, 1, '홍길동', '미술(2)', '1(2학년 1반)')]),
      noRoster
    );
    expect(tt.unmatchedRows).toBe(0);
    expect(tt.courses.find((c) => c.subject === '문학')!.students.length).toBe(1);
  });

  it('L07 편성표에 없는 수업은 이동반 0으로 만들고, 이름에 "0반"을 붙이지 않는다', () => {
    const tt = buildTimetable(courseSheet([]), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A-경제')]), noRoster);
    const c = tt.courses[0];
    expect(tt.unmatchedRows).toBe(1);
    expect(c.section).toBe(0);
    expect(courseLabel(c)).toBe('2학년 A블록');
    expect(teacherText(c)).toBe('(편성표에 없음)');
  });

  it('L08 이동반 0인 임시 수업은 편성표(courseGrid)의 "0반" 열이 아니라 따로(outside) 모은다', () => {
    const tt = buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A-경제', '경제(3)')]), enrollSheet([erow(2, 1, 1, '홍길동', '물리(3)', '탐B-물리')]), noRoster);
    const g = courseGrid(tt.courses);
    expect(g.sections).toEqual([1]);
    expect(g.outside.map((c) => c.subject)).toEqual(['물리']);
  });

  it('L09 분반 학생 수 0: 통계가 NaN·오류 없이 0으로 나온다', () => {
    const tt = buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A-경제', '경제(3)'), crow(2, 'A', 2, '법', '', '탐A-법', '법(3)')]), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A-경제')]), noRoster);
    const b = blockSummary(tt.courses)[0];
    expect(b).toMatchObject({ block: 'A', courses: 2, students: 1, min: 0, max: 1, avg: 0.5 });
    expect(classSpread(tt.courses.find((c) => c.subject === '법')!)).toEqual([]);
    expect(subjectSummary(tt.courses).find((s) => s.subject === '법')!.students).toBe(0);
    expect(classBlockMatrix(tt, 2).cell(1, 'A')).toEqual({ courses: 1, students: 1 });
  });

  it('L10 학기 바뀜: 학생편성현황이 다른 학기 것이면 경고(읽기는 그대로, 시트 고르기는 결정 대기)', () => {
    const oldEnroll = enrollSheet([[2026, 1, '2학년', '1반', 1, '홍길동', '', '경제(3)', '탐A-경제']]);
    const tt = buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A-경제', '경제(3)')]), oldEnroll, noRoster);
    expect(tt.semester).toBe(2);
    expect(tt.courses[0].students.length).toBe(1);
    expect(tt.warnings.join(' ')).toContain('2026학년도 1학기 것인데, 담당 수업은 2026학년도 2학기');
    // 같은 학기면 경고 없음
    const ok = buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A-경제', '경제(3)')]), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A-경제')]), noRoster);
    expect(ok.warnings).toEqual([]);
  });

  it('L11 학년도가 "2026학년도 2학기" 한 칸 서식이거나 12줄 밖이어도 읽는다', () => {
    const rows: R = [['2026학년도 2학기'], [], [], [], [], [], [], [], [], [], [], [], [], CH, crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)')];
    const tt = buildTimetable(rows, enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A')]), noRoster);
    expect(tt.year).toBe(2026);
    expect(tt.semester).toBe(2);
    const far: R = [[], [], [], [], [], [], [], [], [], [], [], [], ['학년도', 2025], CH, crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)')];
    expect(buildTimetable(far, enrollSheet([]), noRoster).year).toBe(2025);
  });

  it('L12 학생 1200명 × 수업 14개 만드는 시간(큰 학교)', () => {
    const crs: R = [];
    for (let i = 1; i <= 14; i++) crs.push(crow(2, String.fromCharCode(64 + ((i - 1) % 8) + 1), i, `과목${i}`, `교사${i}`, `탐${i}`, `과목${i}(3)`));
    const en: R = [];
    for (let c = 1; c <= 12; c++)
      for (let n = 1; n <= 100; n++) for (let i = 1; i <= 14; i++) en.push(erow(2, c, n, `학생${c}_${n}`, `과목${i}(3)`, `탐${i}`));
    const t0 = Date.now();
    const tt = buildTimetable(courseSheet(crs), enrollSheet(en), noRoster);
    const ms = Date.now() - t0;
    expect(tt.students.length).toBe(1200);
    expect(ms).toBeLessThan(3000);
    console.log('L12 ms', ms);
  });
});

describe('lookup: 검색', () => {
  const tt = buildTimetable(
    courseSheet([crow(2, 'A', 1, '경제', '김마상', '탐A', '경제(3)')]),
    enrollSheet([
      erow(2, 1, 1, '김나상', '경제(3)', '탐A'),
      erow(2, 3, 5, '김나상', '경제(3)', '탐A'), // 동명이인
      erow(2, 1, 2, '김 나상', '경제(3)', '탐A'), // 이름에 공백
      erow(2, 1, 3, 'John Smith', '경제(3)', '탐A'),
      erow(2, 11, 4, '박열한', '경제(3)', '탐A')
    ]),
    noRoster
  );

  it('L13 동명이인은 모두 나오고 학번순(이름 공백 무시)', () => {
    expect(searchStudents(tt, '김나상').map((s) => s.id)).toEqual(['20101', '20102', '20305']);
  });

  it('L14 이름에 공백이 있는 학생("김 나상")·영문 이름("john")도 공백·대소문자 무시하고 찾는다', () => {
    expect(searchStudents(tt, '김나상').length).toBe(3);
    expect(searchStudents(tt, 'john').length).toBe(1);
    expect(searchStudents(tt, 'JOHN SMITH').length).toBe(1);
  });

  it('L15 빈값·공백·특수문자·자모만: 오류 없이 빈 결과', () => {
    for (const q of ['', '   ', '(', '.*', '\\', '[', '-', '2-', 'ㄱ', 'ㅂㅇㅎ', '%', '😀']) {
      expect(() => searchStudents(tt, q)).not.toThrow();
      expect(searchStudents(tt, q)).toEqual([]);
    }
  });

  it('L16 "2학년 1반 3번"·전각 숫자도 찾는다', () => {
    expect(searchStudents(tt, '2학년 1반').length).toBe(3);
    expect(searchStudents(tt, '2학년 1반 3번').map((s) => s.name)).toEqual(['John Smith']);
    expect(searchStudents(tt, '２０１０１').map((s) => s.id)).toEqual(['20101']);
    expect(searchStudents(tt, '2-1').length).toBe(3); // 반 전체
    expect(searchStudents(tt, '2-11-4').map((s) => s.name)).toEqual(['박열한']);
  });

  it('L17 결과가 많으면 searchStudents는 40명, searchStudentsAll은 전체(화면은 "N명 중 40명만" 안내)', () => {
    const en: R = [];
    for (let n = 1; n <= 60; n++) en.push(erow(1, 1 + (n % 3), n, `김학생${n}`, '경제(3)', '탐A'));
    const big = buildTimetable(courseSheet([]), enrollSheet(en), noRoster);
    expect(searchStudents(big, '김').length).toBe(40);
    expect(searchStudentsAll(big, '김').length).toBe(60);
    expect(searchStudents(big, '2').length).toBe(0); // 학번 '2…'는 2학년인데 1학년뿐이라 0
    expect(searchStudents(big, '1').length).toBe(40);
  });
});

describe('lookup: 교사·블록·정렬', () => {
  it('L18 교사 칸에 "김마상(국어)/박철수(수학)"처럼 괄호가 여러 개여도 두 사람 모두 잡힌다', () => {
    expect(sameTeacher('김마상(국어)/박철수(수학)', '박철수')).toBe(true);
    expect(sameTeacher('김마상(국어)/박철수(수학)', '김마상')).toBe(true);
    expect(sameTeacher('김마상(국어)', '박철수(수학)')).toBe(false);
  });

  it('L19 교사 칸을 공백으로 나눠 쓴 "김마상 박철수"도 두 사람 모두 잡힌다(낱말이 3글자 이상일 때만 나눔)', () => {
    expect(sameTeacher('김마상 박철수', '박철수')).toBe(true);
    expect(sameTeacher('김마상 박철수', '김마상')).toBe(true);
    // 성과 이름을 띄어 쓴 이름은 나누지 않음(성만 같은 다른 사람과 섞이지 않게)
    expect(sameTeacher('남궁 민수', '남궁 철')).toBe(false);
    expect(sameTeacher('박 철수', '박철수')).toBe(true);
    expect(splitTeachers('김마상 박철수')).toEqual(['김마상', '박철수']);
    expect(splitTeachers('김마상(국어)/박철수')).toEqual(['김마상(국어)', '박철수']);
  });

  it('L20 같은 이름 교사 둘: 편성표에 이름뿐이라 둘의 수업이 서로의 "내 수업"에 섞인다(결정 대기, 괄호는 비교 안 함)', () => {
    expect(sameTeacher('김영수', '김영수')).toBe(true);
    // 구분 수단 없음: '김영수(국어)'와 '김영수(수학)'도 둘 다 같다고 본다
    expect(sameTeacher('김영수(수학)', '김영수(국어)')).toBe(true);
  });

  it('L21 교사 칸에 쉼표·가운뎃점·슬래시는 지원', () => {
    expect(sameTeacher('김마상, 박철수', '박철수')).toBe(true);
    expect(sameTeacher('김마상·박철수', '박철수')).toBe(true);
    expect(sameTeacher('김마상/박철수', '김마상')).toBe(true);
    expect(sameTeacher('', '김마상')).toBe(false);
    expect(sameTeacher('김마상', '')).toBe(false);
  });

  it('L22 과목 요약의 교사 나누기도 공백 구분을 나눈다', () => {
    const tt = buildTimetable(courseSheet([crow(2, 'A', 1, '경제', '김마상 박철수', '탐A', '경제(3)')]), enrollSheet([erow(2, 1, 1, '홍길동', '경제(3)', '탐A')]), noRoster);
    expect(subjectSummary(tt.courses)[0].teachers).toEqual(['김마상', '박철수']);
  });

  it('L23 강의실 이름이 "B동 201"·"A관 3층"·"PC실"이면 블록이 아니라 공통', () => {
    expect(blockFromRoom('B동 201')).toBe('공통');
    expect(blockFromRoom('A관 3층')).toBe('공통');
    expect(blockFromRoom('PC실')).toBe('공통');
    expect(blockFromRoom('탐D - 경제')).toBe('D');
    expect(blockFromRoom('선A-물리')).toBe('A');
  });

  it('L24 블록이 I 이상(9블록)이어도 정렬은 되고 색만 회색', () => {
    const tt = buildTimetable(courseSheet([crow(2, 'I', 1, '심화', 'X', '탐I', '심화(3)'), crow(2, 'A', 1, '경제', 'Y', '탐A', '경제(3)')]), enrollSheet([]), noRoster);
    expect(tt.courses.map((c) => c.block)).toEqual(['A', 'I']);
    expect(compareCourse(tt.courses[0], tt.courses[1])).toBeLessThan(0);
  });
});

// ---------------------------------------------------------------- 시간표 확인

const T = (...rows: (string | undefined)[][]): (string | undefined)[][] => rows;
const std = (extra: (string | undefined)[][]): (string | undefined)[][] =>
  T(['2026학년도 2학기 교사시간표 — 교사별 주간 시간표'], [], ['교사', '월', undefined, '화', undefined], [undefined, '1교시', '2교시', '1교시', '2교시'], ...extra);

describe('schedule: 격자 서식 변화', () => {
  it('S01 교시가 7→8로 늘어도 읽는다', () => {
    const head = ['교사', '월', ...Array(7).fill(undefined)];
    const sub = [undefined, ...[1, 2, 3, 4, 5, 6, 7, 8].map((p) => `${p}교시`)];
    const g = parseGrid('t', [['제목'], head, sub, ['김사상', ...Array(7).fill(undefined), '209 화언']])!;
    expect(g.periods).toBe(8);
    expect(g.rows[0].slots).toEqual([{ day: 0, period: 8, text: '209 화언' }]);
  });

  it('S02 토요일 열이 있으면 금요일과 섞지 않고 6일(토=5)로 읽는다', () => {
    const rows = [['교사', '월', undefined, '금', undefined, '토', undefined], [undefined, '1교시', '2교시', '1교시', '2교시', '1교시', '2교시'], ['김사상', undefined, undefined, 'fri1', undefined, 'sat1', undefined]];
    const g = parseGrid('t', rows)!;
    expect(g.rows[0].slots.length).toBe(2);
    expect(g.rows[0].slots.filter((s) => s.day === 4).length).toBe(1);
    expect(g.rows[0].slots.filter((s) => s.day === 5).map((s) => s.text)).toEqual(['sat1']);
    expect(g.days).toBe(6);
    expect(dayNames(g)).toEqual(['월', '화', '수', '목', '금', '토']);
    expect(busyBySlot(g, ['김사상']).length).toBe(12); // 6일 × 2교시
    // 토요일 열이 비어 있으면 5일
    const empty = parseGrid('t', [rows[0], rows[1], ['김사상', undefined, undefined, 'fri1', undefined, undefined, undefined]])!;
    expect(empty.days).toBe(5);
    expect(todayIndex(new Date(2026, 11, 12), 6)).toBe(5);
    expect(todayIndex(new Date(2026, 11, 12), 5)).toBe(-1);
  });

  it('S03 교사 사이에 빈 줄(부서 구분 줄)이 있어도 끝까지 읽고, "합계" 줄·다음 격자 머리글에서 멈춘다', () => {
    const g = parseGrid('t', std([['김사상', '209 화언', undefined, undefined, undefined], [undefined, undefined, undefined, undefined, undefined], ['인아상', undefined, '302 논술', undefined, undefined]]))!;
    expect(g.rows.map((r) => r.name)).toEqual(['김사상', '인아상']);
    const g2 = parseGrid('t', std([['김사상', '209 화언'], [], ['합계', '1'], ['※ 이 표는 2학기 기준입니다. 바뀌면 다시 올립니다.'], ['다른줄', 'x']]))!;
    expect(g2.rows.map((r) => r.name)).toEqual(['김사상']);
    const g3 = parseGrid('t', std([['김사상', '209 화언'], [], ['학급', '월', undefined, '화', undefined], [undefined, '1교시', '2교시', '1교시', '2교시'], ['1학년 1반', '국어']]))!;
    expect(g3.rows.map((r) => r.name)).toEqual(['김사상']);
  });

  it('S04 머리글이 "교사명"·"월요일" 같은 표기여도 격자를 찾는다', () => {
    const a = parseGrid('t', [['교사명', '월', undefined], [undefined, '1교시', '2교시'], ['김사상', 'x', undefined]]);
    const b = parseGrid('t', [['교사', '월요일', undefined], [undefined, '1교시', '2교시'], ['김사상', 'x', undefined]]);
    expect(a).toBeDefined();
    expect(a!.kind).toBe('teacher');
    expect(b).toBeDefined();
    expect(b!.rows[0].slots).toEqual([{ day: 0, period: 1, text: 'x' }]);
  });

  it('S05 교시 머리글에 시간이 같이 있어도("1교시\\n(08:40)") 읽는다', () => {
    const g = parseGrid('t', [['교사', '월', undefined], [undefined, '1교시\n(08:40)', '2교시\n(09:40)'], ['김사상', 'x', undefined]]);
    expect(g).toBeDefined();
    expect(g!.periods).toBe(2);
  });

  it('S06 머리글 두 줄 사이에 빈 줄이 하나 끼어도 찾는다', () => {
    const g = parseGrid('t', [['교사', '월', undefined], [], [undefined, '1교시', '2교시'], ['김사상', 'x', undefined]]);
    expect(g).toBeDefined();
  });

  it('S07 0교시(조회·아침 활동) 칸은 수업으로 세지 않는다', () => {
    const g = parseGrid('t', [['교사', '월', undefined], [undefined, '0교시', '1교시'], ['김사상', '조회', '209 화언']])!;
    expect(g.rows[0].slots).toEqual([{ day: 0, period: 1, text: '209 화언' }]);
  });

  it('S08 빈 칸 대신 "-"·"공강"을 쓴 칸은 빈 칸으로 본다', () => {
    const g = parseGrid('t', std([['김사상', '-', '공강', '209 화언', undefined]]))!;
    expect(g.rows[0].slots.length).toBe(1);
    for (const t of ['-', '–', '—', '·', '공강', ' 공 강 ']) expect(isEmptyMark(t)).toBe(true);
    for (const t of ['국어', '209 화언', '-국어']) expect(isEmptyMark(t)).toBe(false);
  });

  it('S09 둘 이상의 같은 종류 시트: 앞 시트를 쓰고(결정 대기) 나머지 시트 이름을 skipped로 알린다', () => {
    const old = { name: '2026-1학기', rows: std([['옛교사', '209 화언', undefined, undefined, undefined]]) };
    const cur = { name: '2026-2학기', rows: std([['새교사', '209 화언', undefined, undefined, undefined]]) };
    const s = parseSchedule([old, cur]);
    expect(s.teacher!.rows[0].name).toBe('옛교사');
    expect(s.teacher!.sheet).toBe('2026-1학기');
    expect(s.skipped).toEqual(['2026-2학기']);
    expect(parseSchedule([cur]).skipped).toBeUndefined();
  });

  it('S10 격자 없는 파일: 빈 결과(화면은 "표를 찾지 못했습니다")', () => {
    expect(parseSchedule([{ name: 'x', rows: [['아무것도'], [1, 2]] }])).toEqual({});
    expect(parseSchedule([])).toEqual({});
    expect(parseGrid('t', [])).toBeUndefined();
  });
});

describe('schedule: 칸 글자 나누기', () => {
  it('S12 학급 칸에서 교사 없이 공백이 있는 과목("동아리 활동")은 교사로 보지 않는다', () => {
    expect(parseClassSlot('동아리 활동')).toEqual({ subject: '동아리 활동' });
    // 교사 명단을 주면 명단에 있는 끝 낱말만 교사
    expect(parseClassSlot('진로 탐색 김철수', ['김철수'])).toEqual({ subject: '진로 탐색', teacher: '김철수' });
    expect(parseClassSlot('체육 김라상')).toEqual({ subject: '체육', teacher: '김라상' });
  });

  it('S13 교사 이름에 공백("홍 길동")이 있어도 과목·교사를 바르게 나눈다', () => {
    expect(parseClassSlot('E_화작 홍 길동')).toEqual({ block: 'E', subject: '화작', teacher: '홍 길동' });
    expect(parseClassSlot('E_화작 홍 길동', ['홍길동'])).toEqual({ block: 'E', subject: '화작', teacher: '홍 길동' });
  });

  it('S14 합반 표기 "A/B_한탐"은 블록 A/B로 읽는다', () => {
    const s = parseClassSlot('A/B_한탐 남자상');
    expect(s).toEqual({ block: 'A/B', subject: '한탐', teacher: '남자상' });
  });

  it('S15 교사 칸이 두 줄("209 화언\\n304 문학")이면 줄마다 따로(lines) 남긴다', () => {
    const rows = std([['김사상', '209 화언\n304 문학', undefined, undefined, undefined]]);
    const g = parseGrid('t', rows)!;
    const slot = g.rows[0].slots[0];
    expect(slot.text).toBe('209 화언 304 문학'); // 다른 기능이 쓰는 text는 예전처럼 한 줄
    expect(slotTexts(slot).map((t) => parseTeacherSlot(t))).toEqual([
      { room: '209', subject: '화언' },
      { room: '304', subject: '문학' }
    ]);
    expect(parseTeacherSlot('209 화언\n304 문학').subject).toBe('화언');
  });

  it('S16 과목 약칭에 "/"가 있는 합반 표기("화작/문학")는 첫 약칭의 교과', () => {
    expect(subjectOf('화작/문학')).toBe('국어');
    expect(subjectOf('모름/모름')).toBe('기타');
  });

  it('S17 교사 칸 강의실 판정: 숫자가 들어간 첫 토큰이면 강의실(학년 체육관 같은 칸은 현재 동작 기록)', () => {
    expect(parseTeacherSlot('1학년 체육관 체육')).toEqual({ room: '1학년', subject: '체육관 체육' });
    expect(parseTeacherSlot('과학실 물리')).toEqual({ room: undefined, subject: '과학실 물리' });
  });

  it('S18 학급 이름이 "2-9" 표기여도 반으로 읽는다', () => {
    expect(parseClassName('2학년 9반')).toEqual({ grade: 2, cls: 9 });
    expect(parseClassName('2학년9반')).toEqual({ grade: 2, cls: 9 });
    expect(parseClassName('2-9')).toEqual({ grade: 2, cls: 9 });
    expect(parseClassName('합계')).toBeUndefined();
    expect(roomToClass('209', ['2-9'])).toBe('2-9');
  });
});

describe('schedule: 교사 이름·빈 시간', () => {
  const g = parseGrid(
    't',
    std([
      ['김영수', '209 화언', undefined, undefined, undefined],
      ['김영수', undefined, '302 논술', undefined, undefined], // 같은 이름 교사 둘
      ['김마상(국어)', '210 문학', undefined, undefined, undefined],
      ['박 철수', undefined, undefined, '301 수학', undefined]
    ])
  )!;

  it('S19 같은 이름 교사 둘: 이름으로만 찾아 첫 줄만 쓴다(결정 대기, 현재 동작 기록)', () => {
    expect(g.rows.length).toBe(4);
    const b = busyBySlot(g, ['김영수']);
    // 현재: 첫 줄(월1)만 반영, 두 번째 김영수의 월2 수업은 빠짐(동명이인 구분 방법은 관리자 결정 대기)
    expect(b.find((x) => x.day === 0 && x.period === 1)!.busy.length).toBe(1);
    expect(b.find((x) => x.day === 0 && x.period === 2)!.busy.length).toBe(0);
  });

  it('S20 시간표에 없는 교사를 고르면 busyBySlot은 조용히 무시(빈 시간이 실제보다 많이 나옴)', () => {
    const b = busyBySlot(g, ['없는교사']);
    expect(b.every((x) => x.busy.length === 0)).toBe(true);
  });

  it('S21 보강 후보: 수업이 하나도 없는 교사(교장·교감·행정)는 제외', () => {
    const g2 = parseGrid('t', std([['교장', undefined, undefined, undefined, undefined], ['김사상', '209 화언', undefined, undefined, undefined]]))!;
    expect(freeTeachers(g2, 1, 1).map((t) => t.name)).toEqual(['김사상']);
  });

  it('S22 주말: todayIndex는 -1(표에서 "오늘" 표시 없음), 평일은 0~4', () => {
    expect(todayIndex(new Date(2026, 11, 12, 0, 30))).toBe(-1); // 토
    expect(todayIndex(new Date(2026, 11, 13, 23, 59))).toBe(-1); // 일
    expect(todayIndex(new Date(2026, 11, 14, 0, 0))).toBe(0); // 월
  });

  it('S23 교과별 묶기: 시간표에 있고 계정에 없는 교사는 missing, 이름 공백·괄호 차이는 맞춤', () => {
    const teachers: ITeacher[] = [
      { id: '1', name: '김마상', displayName: '김마상', email: 'a@x', dept: '', title: '' },
      { id: '2', name: '박철수', displayName: '박철수', email: 'b@x', dept: '', title: '' }
    ];
    const t = subjectTree(g, teachers);
    expect(t.missing).toEqual(['김영수']); // '박 철수'·'김마상(국어)'는 맞춤
    // 같은 이름 계정이 둘이면 누구인지 몰라 고르지 않고 찾지 못한 이름에 넣는다(CHT-5)
    const two: ITeacher[] = teachers.concat({ id: '3', name: '김마상', displayName: '김마상', email: 'c@x', dept: '', title: '' });
    const ids = subjectTree(g, two).groups.reduce((a, x) => a.concat(x.ids), [] as string[]);
    expect(ids).not.toContain('3');
    expect(ids).not.toContain('1');
  });
});

describe('1회차 검토 반영(B팀): 시간표', () => {
  it('C15 교시 칸이 하나도 없는 글자 줄(국어과·작성 홍길동·2학기)은 교사로 넣지 않는다', () => {
    const rows = [
      ['교사', '월', undefined],
      [undefined, '1교시', '2교시'],
      ['국어과', undefined, undefined],
      ['김사상', '101 국어', undefined],
      [undefined, undefined, undefined],
      ['작성 홍길동', undefined, undefined],
      ['2학기', undefined, undefined],
      ['이수진', undefined, '102 수학']
    ];
    const g = parseGrid('t', rows)!;
    expect(g.rows.map((r) => r.name)).toEqual(['김사상', '이수진']);
  });
});

describe('2회차 검토 반영(B팀): 시간표', () => {
  it('C11 교시 칸이 비어도 격자 안의 사람 이름 줄은 수업 없는 선생님으로 넣는다', () => {
    const rows = [
      ['교사', '월', undefined],
      [undefined, '1교시', '2교시'],
      ['국어과', undefined, undefined],
      ['김사상', '101 국어', undefined],
      ['박상담(상담)', undefined, undefined],
      ['교감', undefined, undefined],
      ['이수진', undefined, '102 수학'],
      ['정보건', undefined, undefined],
      [undefined, undefined, undefined],
      ['홍길동', undefined, undefined],
      ['작성 홍길동', undefined, undefined],
      ['2학기 시간표입니다', undefined, undefined]
    ];
    const g = parseGrid('t', rows)!;
    // 3회차 C8: '교감'은 직위 낱말이라 수업 없는 교사로 넣지 않는다
    expect(g.rows.map((r) => r.name)).toEqual(['김사상', '박상담(상담)', '이수진', '정보건']);
    expect(g.rows.find((r) => r.name === '정보건')!.slots).toEqual([]);
  });
  it('C11 격자 끝 표식 뒤·6자 이상·숫자 줄은 넣지 않는다', () => {
    const rows = [
      ['교사', '월', undefined],
      [undefined, '1교시', '2교시'],
      ['김사상', '101 국어', undefined],
      ['합계', 1, undefined],
      ['이수진', undefined, undefined]
    ];
    expect(parseGrid('t', rows)!.rows.map((r) => r.name)).toEqual(['김사상']);
    expect(personRow('가나다라마바')).toBe(false);
    expect(personRow('김철수2')).toBe(false);
    expect(personRow('김마상(국어)')).toBe(true);
  });
});

describe('3회차 검토 반영(B팀): 시간표 이름 줄', () => {
  it('C8 과목 이름·행정실·교장 같은 낱말은 수업 없는 교사로 보지 않는다', () => {
    ['국어', '수학', '체육', '영어', '미적', '확률과 통계', '행정실', '교무실', '과학실', '교장', '교감', '부장', '국어과', '정보부', '진로부', '연구부', '방송부'].forEach((w) =>
      expect(personRow(w)).toBe(false)
    );
  });
  it('C8 흔한 성씨로 시작하는 3자 이름은 부·과·팀으로 끝나도 교사', () => {
    expect(personRow('김영부')).toBe(true);
    expect(personRow('이정과')).toBe(true);
    expect(personRow('박한팀(국어)')).toBe(true);
    expect(personRow('김철수')).toBe(true);
    expect(personRow('남궁민수')).toBe(true);
    // 4회차: '실·장'으로 끝나는 3자 이름도 성씨로 시작하면 교사, 장소 이름은 아님
    expect(personRow('김은실')).toBe(true);
    expect(personRow('박영실(국어)')).toBe(true);
    expect(personRow('정해장')).toBe(true);
    ['도서실', '음악실', '미술실', '시청각실', '급식실', '교장실'].forEach((w) => expect(personRow(w)).toBe(false));
    // 성씨가 아닌 글자로 시작하면 부서
    expect(personRow('학생부')).toBe(false);
  });
  it('C8 격자: 구분 줄 "국어"는 빠지고 수업 없는 김영부 선생님은 들어간다', () => {
    const rows = [
      ['교사', '월', undefined],
      [undefined, '1교시', '2교시'],
      ['국어', undefined, undefined],
      ['김사상', '101 국어', undefined],
      ['김영부', undefined, undefined]
    ];
    expect(parseGrid('t', rows)!.rows.map((r) => r.name)).toEqual(['김사상', '김영부']);
  });
});
