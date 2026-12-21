jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { EXPORT_HEADERS, EXPORT_MARK, buildExportRows, exportClasses } from './studentExport';
import { loadExcelJS } from './excelSplit';
import { textWorkbook } from './myClassStore';
import { COMMON_BLOCK, ICourse, ITimetable, ITTStudent } from './timetable';
import { IStudent, IHomeroom } from './classify';
import { IClubRow, IStudentDetail } from './myClass';

// 1.74.0 전체 재학생 정보 엑셀: 상황별 회귀 테스트
const st = (grade: number, cls: number, num: number, name: string, email?: string): IStudent => ({ grade, cls, num, name, email });
const hr = (grade: number, cls: number, teacherName: string): IHomeroom => ({ grade, cls, teacherName });
const det = (grade: number, cls: number, num: number, name: string, x: Partial<IStudentDetail> = {}): IStudentDetail => ({
  id: `${grade}${String(cls).padStart(2, '0')}${String(num).padStart(2, '0')}`,
  grade,
  cls,
  num,
  name,
  ...x
});
function tt(list: { id: string; name: string; courses: [string, string, string][] }[]): ITimetable {
  const byId: { [id: string]: ITTStudent } = {};
  const students: ITTStudent[] = [];
  const courses: ICourse[] = [];
  list.forEach((s) => {
    const t: ITTStudent = { id: s.id, grade: +s.id[0], cls: +s.id.slice(1, 3), num: +s.id.slice(3), name: s.name, courses: [] };
    s.courses.forEach(([block, subject, teacher], i) => {
      const c: ICourse = { key: `${s.id}-${i}`, grade: t.grade, block, section: 1, subject, short: subject, teacher, room: '', course: subject, remark: '', students: [t] };
      t.courses.push(c);
      courses.push(c);
    });
    byId[s.id] = t;
    students.push(t);
  });
  return { courses, students, byId, unmatchedRows: 0, emptyRows: 0, warnings: [] };
}
const col = (h: string): number => EXPORT_HEADERS.indexOf(h);
const body = (rows: string[][]): string[][] => rows.slice(1);
const TODAY = '2026-12-10';

describe('전체 재학생 엑셀', () => {
  it('머리글 첫 줄', () => {
    const r = buildExportRows({ students: [], homerooms: [], details: {}, today: TODAY });
    expect(r).toEqual([EXPORT_HEADERS]);
  });

  it('기본: 명단+담임+상세가 한 줄로', () => {
    const r = body(
      buildExportRows({
        students: [st(1, 1, 1, '김가', 'a@s.kr')],
        homerooms: [hr(1, 1, '박담임')],
        details: { '1-1': [det(1, 1, 1, '김가', { birth: '2010.01.02.', phone: '010-1', parentPhone: '010-2', note: '민감' })] },
        today: TODAY
      })
    );
    expect(r).toHaveLength(1);
    const x = r[0];
    expect(x[col('학번')]).toBe('10101');
    expect(x[col('담임')]).toBe('박담임');
    expect(x[col('MS 계정')]).toBe('a@s.kr');
    expect(x[col('생년월일')]).toBe('2010.01.02.');
    expect(x[col('학생 전화')]).toBe('010-1');
    expect(x[col('보호자 전화')]).toBe('010-2');
    expect(x.join('|')).not.toContain('민감');
  });

  it('반·번호 순으로 정렬', () => {
    const r = body(
      buildExportRows({ students: [st(2, 1, 2, '나'), st(1, 3, 1, '다'), st(1, 1, 5, '라'), st(1, 1, 1, '마')], homerooms: [], details: {}, today: TODAY })
    );
    expect(r.map((x) => x[0])).toEqual(['10101', '10105', '10301', '20102']);
  });

  it('상세 파일이 없는 반은 빈칸으로 학생은 나옴', () => {
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: { '1-1': undefined }, today: TODAY }));
    expect(r).toHaveLength(1);
    expect(r[0][col('생년월일')]).toBe('');
  });

  it('이름이 다른 상세 줄은 붙이지 않고 따로 넣지도 않음', () => {
    const r = body(buildExportRows({ students: [st(1, 1, 1, '새학생')], homerooms: [], details: { '1-1': [det(1, 1, 1, '옛학생', { birth: '2010.01.01.' })] }, today: TODAY }));
    expect(r).toHaveLength(1);
    expect(r[0][col('이름')]).toBe('새학생');
    expect(r[0][col('생년월일')]).toBe('');
  });

  it('학적변동 전출(지난 날짜)은 빠짐', () => {
    const r = body(
      buildExportRows({ students: [st(1, 1, 1, '김가'), st(1, 1, 2, '이나')], homerooms: [], details: {}, moves: [{ kind: '전출', id: '10102', name: '이나', outDate: '2026-11-01', inDate: '' }], today: TODAY })
    );
    expect(r.map((x) => x[col('이름')])).toEqual(['김가']);
  });

  it('앞날 전출은 남고 학적 칸에 예정', () => {
    const r = body(buildExportRows({ students: [st(1, 1, 2, '이나')], homerooms: [], details: {}, moves: [{ kind: '전출', id: '10102', name: '이나', outDate: '2026-12-20', inDate: '' }], today: TODAY }));
    expect(r).toHaveLength(1);
    expect(r[0][col('학적')]).toBe('전출 예정 2026-12-20');
  });

  it('전입생(명단에 없음)은 들어가고 학적 칸에 전입', () => {
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: {}, moves: [{ kind: '전입', id: '10130', name: '전입생', outDate: '', inDate: '2026-11-01' }], today: TODAY }));
    expect(r.map((x) => x[col('이름')])).toEqual(['김가', '전입생']);
    expect(r[1][col('학적')]).toBe('전입 2026-11-01');
  });

  it('앞날 전입은 아직 넣지 않음', () => {
    const r = body(buildExportRows({ students: [], homerooms: [hr(1, 1, '박')], details: {}, moves: [{ kind: '전입', id: '10130', name: '전입생', outDate: '', inDate: '2027-01-05' }], today: TODAY }));
    expect(r).toHaveLength(0);
  });

  it("담임이 '빠짐'으로 뺀 학생은 빠짐", () => {
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: { '1-1': [det(1, 1, 1, '김가', { mark: '빠짐' })] }, today: TODAY }));
    expect(r).toHaveLength(0);
  });

  it("'유지'는 학적변동 전출이어도 남김", () => {
    const r = body(
      buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: { '1-1': [det(1, 1, 1, '김가', { mark: '유지' })] }, moves: [{ kind: '전출', id: '10101', name: '김가', outDate: '2026-11-01', inDate: '' }], today: TODAY })
    );
    expect(r).toHaveLength(1);
  });

  it('다른 반 학적변동은 이 반에 붙지 않음', () => {
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: {}, moves: [{ kind: '전출', id: '10201', name: '김가', outDate: '2026-11-01', inDate: '' }], today: TODAY }));
    expect(r).toHaveLength(1);
  });

  it('동아리·지도 교사', () => {
    const clubs: IClubRow[] = [{ id: '10101', name: '김가', club: '로봇반', teachers: [{ name: '김영수' }, { name: '이민지' }] }];
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: {}, clubs, today: TODAY }));
    expect(r[0][col('동아리')]).toBe('로봇반');
    expect(r[0][col('동아리 지도 교사')]).toBe('김영수, 이민지');
  });

  it('같은 학번이라도 이름이 다른 동아리 줄은 붙지 않음', () => {
    const clubs: IClubRow[] = [{ id: '10101', name: '옛학생', club: '로봇반', teachers: [] }];
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: {}, clubs, today: TODAY }));
    expect(r[0][col('동아리')]).toBe('');
  });

  it('선택 과목은 공통 빼고 과목(선생님)마다 한 열, 듣는 학생은 0', () => {
    const t = tt([{ id: '20101', name: '김가', courses: [[COMMON_BLOCK, '국어', '박국'], ['A', '물리학Ⅰ', '김물'], ['B', '경제', '']] }]);
    const all = buildExportRows({ students: [st(2, 1, 1, '김가')], homerooms: [], details: {}, tt: t, today: TODAY });
    expect(all[0]).toEqual(EXPORT_HEADERS.concat(['경제', '물리학Ⅰ(김물)']));
    expect(all[0]).not.toContain('국어(박국)');
    expect(all[1].slice(EXPORT_HEADERS.length)).toEqual([EXPORT_MARK, EXPORT_MARK]);
    expect(EXPORT_MARK).toBe('0');
  });

  it('머리글 순서: 동아리 지도 교사 → 학적 → 과목들', () => {
    const t = tt([{ id: '20101', name: '김가', courses: [['A', '역학과 에너지', '이준규']] }]);
    const h = buildExportRows({ students: [st(2, 1, 1, '김가')], homerooms: [], details: {}, tt: t, today: TODAY })[0];
    expect(h.indexOf('학적')).toBe(h.indexOf('동아리 지도 교사') + 1);
    expect(h.indexOf('역학과 에너지(이준규)')).toBe(h.indexOf('학적') + 1);
    expect(h).not.toContain('선택 과목(선생님)');
  });

  it('듣지 않는 과목 칸은 빈칸, 같은 과목도 선생님이 다르면 다른 열', () => {
    const t = tt([
      { id: '20101', name: '김가', courses: [['A', '물리학Ⅱ', '이준규'], ['B', '경제', '김영']] },
      { id: '20102', name: '나나', courses: [['A', '물리학Ⅱ', '김애숙']] }
    ]);
    const r = buildExportRows({ students: [st(2, 1, 1, '김가'), st(2, 1, 2, '나나')], homerooms: [], details: {}, tt: t, today: TODAY });
    const c = (h: string): number => r[0].indexOf(h);
    expect(r[0].slice(EXPORT_HEADERS.length)).toEqual(['경제(김영)', '물리학Ⅱ(김애숙)', '물리학Ⅱ(이준규)']);
    expect(r[1][c('물리학Ⅱ(이준규)')]).toBe('0');
    expect(r[1][c('물리학Ⅱ(김애숙)')]).toBe('');
    expect(r[2][c('물리학Ⅱ(김애숙)')]).toBe('0');
    expect(r[2][c('경제(김영)')]).toBe('');
  });

  it('과목 열은 학년 순(2학년 과목이 3학년 과목보다 앞), 아무도 안 듣는 과목은 열 없음', () => {
    const t = tt([
      { id: '30101', name: '삼학', courses: [['A', '가나 과목', '선']] },
      { id: '20101', name: '이학', courses: [['A', '하하 과목', '선']] },
      { id: '20199', name: '빠진학생', courses: [['B', '아무도 없음', '선']] }
    ]);
    const r = buildExportRows({ students: [st(3, 1, 1, '삼학'), st(2, 1, 1, '이학')], homerooms: [], details: {}, tt: t, today: TODAY });
    expect(r[0].slice(EXPORT_HEADERS.length)).toEqual(['하하 과목(선)', '가나 과목(선)']);
  });

  it('같은 과목을 두 번(분반 둘) 들어도 열 하나', () => {
    const t = tt([{ id: '20101', name: '김가', courses: [['A', '경제', '김'], ['C', '경제', '김']] }]);
    const r = buildExportRows({ students: [st(2, 1, 1, '김가')], homerooms: [], details: {}, tt: t, today: TODAY });
    expect(r[0].slice(EXPORT_HEADERS.length)).toEqual(['경제(김)']);
    expect(r[1].slice(EXPORT_HEADERS.length)).toEqual(['0']);
  });

  it('수업 정보가 없어도 만들어짐(과목 열 없음)', () => {
    const r = buildExportRows({ students: [st(2, 1, 1, '김가')], homerooms: [], details: {}, today: TODAY });
    expect(r[0]).toEqual(EXPORT_HEADERS);
    expect(r[1]).toHaveLength(EXPORT_HEADERS.length);
  });

  it('엑셀 파일: 필터 단추·머리글과 이름까지 고정·0은 글자', async () => {
    const t = tt([{ id: '20101', name: '김가', courses: [['A', '역학과 에너지', '이준규']] }]);
    const rows = buildExportRows({ students: [st(2, 1, 1, '김가')], homerooms: [], details: {}, tt: t, today: TODAY });
    const buf = await textWorkbook([{ name: '재학생', rows, filter: true, freezeCols: 5, wrapHeader: true, centerFrom: EXPORT_HEADERS.length }]);
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const ws = wb.getWorksheet('재학생')!;
    expect(ws.autoFilter).toBeTruthy();
    const v = ws.views[0] as { xSplit?: number; ySplit?: number };
    expect(v.ySplit).toBe(1);
    expect(v.xSplit).toBe(5);
    const mark = ws.getRow(2).getCell(EXPORT_HEADERS.length + 1);
    expect(mark.value).toBe('0');
    expect(mark.alignment && mark.alignment.horizontal).toBe('center');
    expect(ws.getRow(1).getCell(EXPORT_HEADERS.length + 1).alignment.wrapText).toBe(true);
    expect(ws.getRow(1).height).toBeGreaterThan(30);
  });

  it('담임 둘(같은 반 두 줄)은 쉼표', () => {
    const r = body(buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [hr(1, 1, '박'), hr(1, 1, '최')], details: {}, today: TODAY }));
    expect(r[0][col('담임')]).toBe('박, 최');
  });

  it('반 목록: 담임 명단만 있는 반·학생만 있는 반 모두, 겹침 없음, 잘못된 반 번호 무시', () => {
    expect(exportClasses([st(1, 2, 1, 'a'), st(1, 1, 1, 'b')], [hr(1, 1, 'x'), hr(0, 1, 'y'), hr(3, 1, 'z')])).toEqual([
      { grade: 1, cls: 1 },
      { grade: 1, cls: 2 },
      { grade: 3, cls: 1 }
    ]);
  });

  it('모든 칸은 글자', () => {
    const r = buildExportRows({ students: [st(1, 1, 1, '김가')], homerooms: [], details: {}, today: TODAY });
    r.forEach((row) => {
      expect(row).toHaveLength(EXPORT_HEADERS.length);
      row.forEach((c) => expect(typeof c).toBe('string'));
    });
  });

  it('학생이 많아도(30반×30명) 모두', () => {
    const students: IStudent[] = [];
    for (let g = 1; g <= 3; g++) for (let c = 1; c <= 10; c++) for (let n = 1; n <= 30; n++) students.push(st(g, c, n, `학생${g}${c}${n}`));
    expect(body(buildExportRows({ students, homerooms: [], details: {}, today: TODAY }))).toHaveLength(900);
  });
});
