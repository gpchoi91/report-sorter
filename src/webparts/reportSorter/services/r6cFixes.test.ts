/* eslint-disable @typescript-eslint/no-explicit-any */
/** 6회차 R6B-1·R6B-2·R6C-2·R6C-3: 번호가 바뀐 명단의 엑셀·번호 옮기기, 지도 당번 선생님 명단, 한 지도만 읽기. 이름·주소는 지어낸 것 */
import { IStudent } from './classify';
import { DUTY_KINDS, DutyStore } from './duty';
import { numberMoves } from './myClassStore';
import { EXPORT_HEADERS, IExportInput, buildExportRows, exportNotEnrolled } from './studentExport';
import { clearTeacherCache, dutyTeacherSource, loadTeacherList } from './teachers';
import { buildTimetable } from './timetable';

const S = (id: string, name: string, formalName?: string): IStudent => ({ grade: Number(id[0]), cls: Number(id.slice(1, 3)), num: Number(id.slice(3)), name, ...(formalName ? { formalName } : {}) });

describe('재학생 정보 엑셀의 선택 과목(R6B-1)', () => {
  // 수강은 옛 번호: 20102 정가차 = 물리학, 20103 윤가카 = 생명과학
  const course = [['학년도', '2027', '학기', '1'], ['학년', '블록', '이동반', '개설강의실', '과목', '교사'], ['2', 'A', '1', 'A201', '물리학', '물리쌤'], ['2', 'A', '2', 'A202', '생명과학', '생명쌤']];
  const enroll = [
    ['학년도', '학기', '학년', '반', '번호', '성명', '개설강의실', '개설과목'],
    ['2027', '1', '2', '1', '2', '정가차', 'A201', '물리학'],
    ['2027', '1', '2', '1', '3', '윤가카', 'A202', '생명과학']
  ];
  const input = (students: IStudent[]): IExportInput => ({ students, homerooms: [], details: {}, tt: buildTimetable(course, enroll, students), today: '2027-03-08' });
  const marks = (o: IExportInput): string[][] => buildExportRows(o).map((r) => r.slice(EXPORT_HEADERS.length));

  it('번호가 바뀐 명단에서 그 번호를 쓰던 다른 학생의 과목이 찍히지 않고, 찾지 못한 학생으로 센다', () => {
    const o = input([S('20102', '이가자'), S('20103', '정가차')]);
    expect(marks(o)).toEqual([[], [], []]);
    expect(exportNotEnrolled(o)).toEqual(['20102', '20103']);
  });
  it('번호와 이름(정식 이름 포함)이 맞는 학생은 그대로, 수강 자료가 없는 학년은 세지 않는다', () => {
    const o = input([S('10101', '하나둘'), S('20102', '정가차'), S('20103', '단비', '윤가카')]);
    expect(marks(o)).toEqual([['물리학(물리쌤)', '생명과학(생명쌤)'], ['', ''], ['0', ''], ['', '0']]);
    expect(exportNotEnrolled(o)).toEqual([]);
  });
});

it('번호가 그대로인 다른 반 동명이인은 바뀐 학생으로 알리지 않는다(R6B-2)', () => {
  const r = numberMoves([S('20102', '정가차'), S('20202', '정가차')], [S('20103', '정가차'), S('20202', '정가차')]);
  expect([r.moves, r.unsure.map((m) => m.from)]).toEqual([[], ['20102']]);
});

describe('지도 당번 선생님 명단: 그룹이 없으면 더한 분만(R6C-2)', () => {
  const user = (n: string): any => ({ id: n, displayName: n, mail: `${n}@s.kr`, userPrincipalName: `${n}@s.kr`, accountEnabled: true });
  const graph = (fail?: number): any => ({
    listUsers: async () => ['t001', 't002', 't003'].map(user),
    listGroupUsers: async () => ['t001', 't002'].map(user),
    call: async (_m: string, u: string) => {
      const id = /users\/(t\d+)/.exec(u)![1];
      if (fail && id === 't003') throw Object.assign(new Error('x'), { status: fail });
      return user(id);
    }
  });
  const T3 = { name: '셋', email: 't003@s.kr' };
  const T2 = { name: '둘', email: 't002@s.kr' };
  const load = async (g: any, src: any): Promise<string[]> => (await loadTeacherList(g, src, 'me@s.kr')).map((t) => t.id);
  beforeEach(() => clearTeacherCache());

  it('더한 분만 들어가고, 앱 선생님 명단의 규칙(그룹 없음 = 학교 계정 전체)은 그대로다', async () => {
    expect(await load(graph(), dutyTeacherSource({ groups: [], include: [T2, T3] }))).toEqual(['t002', 't003']);
    expect(await load(graph(), { groups: [], include: [T2, T3], exclude: [] })).toEqual(['t001', 't002', 't003']);
    expect(await load(graph(), dutyTeacherSource({ groups: [{ mail: 'g@s.kr' }], include: [T3], exclude: ['T001@s.kr'] }))).toEqual(['t002', 't003']);
  });
  it('없어진 계정만 빼고, 잠깐 못 읽은 분이 있으면 그분을 말없이 빼지 않고 멈춘다', async () => {
    expect(await load(graph(404), dutyTeacherSource({ include: [T2, T3] }))).toEqual(['t002']);
    clearTeacherCache();
    await expect(load(graph(503), dutyTeacherSource({ include: [T2, T3] }))).rejects.toThrow();
  });
});

it('한 지도만 새로 읽기: 다른 지도 파일을 못 읽어도 이어 가고, 그 지도를 못 읽었을 때만 멈춘다(R6C-3)', async () => {
  const s = new DutyStore({} as any, {} as any);
  const [good, bad] = DUTY_KINDS;
  DUTY_KINDS.forEach((k) => {
    const p = s.parts[k.key] as any;
    p.load = async () => {
      if (k === bad) throw new Error('당번표 양식이 바뀌었습니다');
      p.book = { teachers: [{ name: '가나', email: 't001@s.kr' }], days: [], requests: [], webUrl: '' };
    };
  });
  expect((await s.loadFor([good]))!.kindTeachers[good.key]).toEqual([{ name: '가나', email: 't001@s.kr' }]);
  await expect(s.loadFor([bad])).rejects.toThrow('양식이 바뀌었습니다');
});
