jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { apartRows, bookName, buildCaBook, hasScores } from './caBook';
import { demoCsv, demoDraft, demoRows } from './caDemo';
import { putJob, putScores } from './caJob';
import { offers } from './caLeast';
import { readCaFile, readCaSheets } from './caRead';
import { solveAll } from './caSolve';
import { CaStore, ICaFile, emptyFile } from './caStore';
import { ICaDraft, addGroup, byKey, emptyDraft, numbered, pairsOf, putStudents, report, setFrom, setSide, sideOf, wipeDraft, nextYear } from './classAssign';
import { loadExcelJS, loadWorkbook, sheetToRows } from './excelSplit';
import { Graph, GraphError } from './graph';
import { checkGraphUrl } from './graphRule.testkit';
import { detectKind, readStudents } from './newYear';
import { StoreConflictError } from './store';
import { ITtSheet } from './ttRead';

Object.assign(globalThis, { TextEncoder: TE, TextDecoder: TD });

const sheet = (rows: (string | number)[][], part = ''): ITtSheet => ({ file: 'a.xlsx', part, rows: rows.map((r, i) => ({ n: i + 1, cells: r.map((text, c) => ({ c, text: String(text) })).filter((x) => x.text !== '') })).filter((r) => r.cells.length) });
const file = (name: string, data: ArrayBuffer | string): File => {
  const buf = typeof data === 'string' ? Uint8Array.from(new TE().encode(data)).buffer : data;
  return { name, size: 1000, arrayBuffer: async () => buf } as unknown as File;
};

describe('성적 엑셀 읽기', () => {
  it('학번만 있어도 읽는다. 평균 줄은 학생이 아니다', () => {
    const r = readCaSheets([sheet([['1학년 성적'], ['학번', '이름', '국어', '평균'], ['10101', '가온별', 90, 88.25], ['11026', '나래별', 70, '71.5점'], ['', '평균', 80, 80]])], 1);
    expect(r).toEqual({ rows: [{ id: '10101', name: '가온별', sc: { 국어: 90, 평균: 88.25 } }, { id: '11026', name: '나래별', sc: { 국어: 70, 평균: 71.5 } }], cols: ['국어', '평균'], bad: [], notes: [] });
  });
  it('요약 줄은 이름이 어떻게 적혀 있어도 학생이 아니고, 옆으로 나란한 표와 시트마다 나뉜 과목을 모두 읽는다', () => {
    const one = readCaSheets([sheet([['번호', '이름', '점수'], [1, '가온별', 90], ['', '학급 평균', 85], ['', '1반 평균', 85], ['', '총점', 85], ['', '학생수', 25]], '1반')], 1);
    expect(one.rows).toEqual([{ id: '10101', name: '가온별', sc: { 점수: 90 } }]);
    const fresh = readCaSheets([sheet([['수험번호', '이름', '점수'], ['0101', '가온별', 90], ['응시자 수', '응시자 수', 1]])], 0);
    expect(fresh.rows.map((x) => x.name)).toEqual(['가온별']);
    const side = readCaSheets([sheet([['학번', '이름', '점수', '학번', '이름', '점수'], [10101, '가온별', 90, 10114, '하온별', 20], [10102, '나래별', 80]])], 1);
    expect(side.rows.map((x) => [x.id, x.name, x.sc['점수']])).toEqual([['10101', '가온별', 90], ['10114', '하온별', 20], ['10102', '나래별', 80]]);
    expect(side.cols).toEqual(['점수']);
    const two = readCaSheets([sheet([['학번', '이름', '점수'], [10101, '가온별', 90], [10102, '나래별', 50]], '국어'), sheet([['학번', '이름', '점수'], [10101, '가온별', 10]], '수학')], 1);
    expect(two.cols).toEqual(['국어 점수', '수학 점수']);
    expect(two.rows[0].sc).toEqual({ '국어 점수': 90, '수학 점수': 10 });
  });
  it('한 시트에 반마다 표가 이어져 있으면 제목의 반을 따르고, 제목을 못 읽으면 앞 반으로 짐작하지 않는다', () => {
    const rows = (t: string[]): (string | number)[][] => [['1반', '', '담임 김담임'], ['번호', '이름', '점수'], [1, '가온별', 90], [2, '나래별', 80], t, ['번호', '이름', '점수'], [1, '다온별', 70], [3, '라온별', 60]];
    expect(readCaSheets([sheet(rows(['2반', '', '담임 박담임']))], 1).rows.map((x) => x.id)).toEqual(['10101', '10102', '10201', '10203']);
    expect(readCaSheets([sheet(rows(['2반', '담임 박담임']))], 1).rows.map((x) => x.name)).toEqual(['가온별', '나래별', '다온별', '라온별']);
    expect(readCaSheets([sheet(rows(['새 표']))], 1).rows.map((x) => x.id)).toEqual(['10101', '10102', undefined, undefined]);
  });
  it("반 칸의 '2-3'은 2학년이고, 번호가 두 자리를 넘으면 학번을 만들지 않는다. 과목마다 되풀이된 머리글에는 윗줄의 과목을 붙인다", () => {
    const r = readCaSheets([sheet([['반', '번호', '이름', '점수'], ['1-3', 2, '가온별', 90], ['2-3', 2, '나래별', 80], ['3반', 157, '다온별', 70]])], 1);
    expect(r.rows.map((x) => [x.id, x.name])).toEqual([['10302', '가온별'], [undefined, '다온별']]);
    expect(r.notes.join()).toContain('1학년이 아닌 학생 1명');
    const t = readCaSheets([sheet([['', '', '국어', '국어', '수학', '수학'], ['학번', '이름', '원점수', '등급', '원점수', '등급'], [10101, '가온별', 90, 2, 80, 3]])], 1);
    expect(t.cols).toEqual(['국어 원점수', '국어 등급', '수학 원점수', '수학 등급']);
  });
  it('번호 칸이 있는 표에서 번호 없는 줄은 학생이 아니다. 요약 말이 아니면 넣지 않았다고 알린다', () => {
    const r = readCaSheets([sheet([['1학년 1반'], ['번호', '성명', '점수'], [1, '가온별', 90], ['담임', '김담임', '(인)'], ['', '만점', 100], ['재적', '26명', ''], ['출력일시', '2026-12-28 10:00', ''], ['', '반 평균', 70]])], 1);
    expect(r.rows.map((x) => x.id)).toEqual(['10101']);
    expect(r.bad.join()).toContain('김담임');
    const f = readCaSheets([sheet([['수험번호', '이름', '점수'], ['0101', '가온별', 90], ['응시자 120명', '전체 평균', 70]])], 0);
    expect(f.rows.length).toBe(1);
    // 요약 말과 같은 이름이라도 학번이 있으면 학생이다
    expect(readCaSheets([sheet([['학번', '이름', '점수'], [10101, '최고', 90], [10102, '인원', 80]])], 1).rows.length).toBe(2);
    expect(readCaSheets([sheet([['이름', '점수'], ['가온별', 90], ['김최고', 80]])], 0).notes.join()).toContain('김최고');
  });
  it('여러 칸짜리 제목 줄에서도 반을 읽고, 못 읽으면 모르는 것으로 둔다. 쪽마다 되풀이된 머리글은 같은 반이다', () => {
    const two = (t: string[], from = 1): (string | undefined)[] =>
      readCaSheets([sheet([['1반'], ['번호', '성명', '점수'], [1, '가온별', 90], [2, '나래별', 80], t, ['번호', '성명', '점수'], [from, '다온별', 70], [from + 1, '라온별', 60]])], 1).rows.map((x) => x.id);
    expect(two(['1학년', '2반', '담임', '김담임'])).toEqual(['10101', '10102', '10201', '10202']);
    expect(two(['2반', '2026-12-28', '담임 김담임'])).toEqual(['10101', '10102', '10201', '10202']);
    expect(two(['', '2반', '재적 3명'])).toEqual(['10101', '10102', '10201', '10202']);
    expect(two(['학급', '2'])).toEqual(['10101', '10102', undefined, undefined]);
    expect(two(['담임', '김담임', '(인)'], 3)).toEqual(['10101', '10102', '10103', '10104']);
    expect(two(['담임', '김담임', '(인)'], 1)).toEqual(['10101', '10102', undefined, undefined]);
  });
  it('학번 칸이 없는 표: 날짜를 반으로 읽지 않고, 긴 제목과 아랫줄이 있어도 반을 읽고, 다른 학년은 넣지 않는다', () => {
    const list = (a: number, n = 2): (string | number)[][] => Array.from({ length: n }, (_, i) => [a + i, ['가온별', '나래별', '다온별', '라온별'][(a + i - 1) % 4], 90 - i]);
    const H = ['번호', '성명', '점수'];
    const ids = (rows: (string | number)[][], part = '', g = 1): (string | undefined)[] => readCaSheets([sheet(rows, part)], g).rows.map((x) => x.id);
    expect(ids([['성적 일람표'], ['', '', '1-8'], H, ...list(1)], '3반')).toEqual(['10301', '10302']);
    expect(ids([['1학년 1반'], ['출력일', '2-5'], H, ...list(1), ['1-8', '', '1/2'], H, ...list(3)])).toEqual(['10101', '10102', '10103', '10104']);
    expect(ids([['1학년 1반'], ['2026학년도 2학기'], H, ...list(1), ['1학년 2반'], ['재적 30명, 응시 29명'], H, ...list(1)])).toEqual(['10101', '10102', '10201', '10202']);
    expect(ids([['2026학년도 2학기 기말고사 1학년 3반 성적일람표'], H, ...list(1)])).toEqual(['10301', '10302']);
    expect(ids([['1학년 1반~10반'], H, ...list(1)])).toEqual([undefined, undefined]);
    expect(ids([H, ...list(1), ['2026.12.28', '', '1/2'], H, ...list(3)], '1반')).toEqual(['10101', '10102', '10103', '10104']);
    // 한 반을 두 단으로
    expect(ids([['1학년 1반'], [...H, ...H], [1, '가온별', 90, 3, '다온별', 70], [2, '나래별', 80, 4, '라온별', 60]]).sort()).toEqual(['10101', '10102', '10103', '10104']);
    expect(ids([['2학년 1반'], H, ...list(1)])).toEqual([]);
    expect(ids([H, ...list(1)], '2-1')).toEqual([]);
  });
  it('시트 이름과 제목의 학년도 보고, 담임 명단과 연번은 학생이나 번호로 넣지 않는다', () => {
    const H = ['반', '번호', '이름', '점수'];
    const two = readCaSheets([sheet([H, [1, 1, '가온별', 90]], '1학년'), sheet([H, [1, 2, '나래별', 80], [3, 1, '다온별', 70]], '2학년')], 1);
    expect([two.rows.map((x) => x.id), two.notes.join()]).toEqual([['10101'], expect.stringContaining('1학년이 아닌 학생 2명')]);
    expect(readCaSheets([sheet([['2026학년도 2학년 2학기 성적'], H, [1, 2, '나래별', 80]])], 1).rows).toEqual([]);
    expect(readCaSheets([sheet([['1반'], ['번호', '이름', '점수'], [1, '가온별', 90]], '2학년')], 1).rows).toEqual([]);
    const t = readCaSheets([sheet([['학번', '이름', '평균'], [10101, '가온별', 90]], '성적'), sheet([['반', '성명', '과목', '인원'], [1, '김담임', '국어', 26]], '담임')], 1);
    expect([t.rows.map((x) => x.name), t.bad.join()]).toEqual([['가온별'], expect.stringContaining('김담임')]);
    const n = readCaSheets([sheet([['번호', '반', '이름', '점수'], [1, 1, '가온별', 90], [2, 1, '나래별', 80], [3, 2, '다온별', 70], [4, 2, '라온별', 60]])], 1);
    expect([n.rows.map((x) => [x.id, x.cls]), n.notes.join()]).toEqual([[1, 1, 2, 2].map((c) => [undefined, c]), expect.stringContaining('끝까지 이어져')]);
  });
  it('숫자가 든 과목 이름과 세 줄 머리글, 반별 비교표, 사이에 낀 반 줄', () => {
    const a = readCaSheets([sheet([['', '', '공통국어1', '공통국어1', '공통수학1', '공통수학1', '평균'], ['학번', '이름', '원점수', '석차등급', '원점수', '석차등급', ''], [10101, '가온별', 90, 1, 70, 3, 80]])], 1);
    expect(a.cols).toEqual(['공통국어1 원점수', '공통국어1 석차등급', '공통수학1 원점수', '공통수학1 석차등급', '평균']);
    const c = readCaSheets([sheet([['학번', '이름', '공통국어1', '공통국어1', '공통수학1'], ['학번', '이름', '지필평가', '수행평가', '지필평가'], ['학번', '이름', '중간', '수행평가', '중간'], [10101, '가온별', 90, 80, 70]])], 1);
    expect(c.cols).toEqual(['공통국어1 지필평가 중간', '공통국어1 수행평가', '공통수학1 지필평가 중간']);
    const H = ['번호', '성명', '점수'];
    expect(readCaSheets([sheet([['반', '1반', '2반', '3반'], ['평균', 70, 71, 72], H, [1, '가온별', 70]], '3반')], 1).rows.map((x) => x.id)).toEqual(['10301']);
    expect(readCaSheets([sheet([['1학년 1반'], H, [1, '가온별', 70], [2, '나래별', 60], ['1학년 2반'], [1, '다온별', 50], [2, '라온별', 40]])], 1).rows.map((x) => x.id)).toEqual(['10101', '10102', '10201', '10202']);
  });
  it('제목의 새 학년은 지금 학년으로 보지 않고, 연번과 옆 표, 학년을 붙인 학반을 알아본다', () => {
    const H = ['반', '번호', '이름', '평균'];
    for (const t of ['2031학년도 2학년 반편성 기초자료', '새 2학년 반배정용', `${nextYear()}학년도 2학년`]) expect(readCaSheets([sheet([[t], H, [1, 2, '가온별', 90]])], 1).rows.map((x) => x.id)).toEqual(['10102']);
    expect(readCaSheets([sheet([H, [1, 2, '가온별', 90]], '2학년 반편성')], 1).rows.map((x) => x.id)).toEqual(['10102']);
    const no = readCaSheets([sheet([['2학년 2학기 성적'], H, [1, 2, '가온별', 90]])], 1);
    expect([no.rows, no.notes.join()]).toEqual([[], expect.stringContaining('제목이나 시트 이름')]);
    const nm = (i: number): string => '가나다라마바사아자차카타'.charAt(i) + '온별';
    // 석차순 명단의 연번
    const n = readCaSheets([sheet([['번호', '반', '이름', '평균'], ...Array.from({ length: 12 }, (_, i) => [i + 1, (i * 5) % 3 + 1, nm(i), 90 - i])])], 1);
    expect([n.rows.filter((x) => x.id).length, n.rows[1].cls, n.notes.join()]).toEqual([0, 3, expect.stringContaining('학번을 만들지 않았습니다')]);
    // 과목별 평균을 옆에 붙인 표
    const a = readCaSheets([sheet([['학번', '이름', '국어', '수학', '', '과목', '평균'], ...Array.from({ length: 6 }, (_, i) => [10101 + i, nm(i), 90 - i, 80 - i, '', ...(i < 2 ? [['국어', '수학'][i], 75 + i] : ['', ''])])])], 1);
    expect([a.cols, a.rows[0].sc, a.notes.join()]).toEqual([['국어', '수학'], { 국어: 90, 수학: 80 }, expect.stringContaining('다른 표로 보고')]);
    const J = ['학반', '번호', '이름', '점수'];
    expect(readCaSheets([sheet([J, [11, 1, '가온별', 90], [13, 1, '나온별', 80], [110, 2, '다온별', 70]])], 1).rows.map((x) => x.id)).toEqual(['10101', '10301', '11002']);
    expect(readCaSheets([sheet([J, [1, 1, '가온별', 90], [10, 1, '나온별', 80], [11, 2, '다온별', 70]])], 1).rows.map((x) => x.id)).toEqual(['10101', '11001', '11102']);
  });
  it('띄엄띄엄 있는 선택 과목은 남기고, 학반 11은 제목에 11반이 있으면 11반이다', () => {
    const nm = (i: number): string => '가나다라마바사아자차카타'.charAt(i) + '온별';
    const pickOne = readCaSheets([sheet([['학번', '이름', '국어', '과정', '물리학', '화학'], ...Array.from({ length: 8 }, (_, i) => [20101 + i, nm(i), 90 - i, 'A', ...(i % 2 ? [80 + i, ''] : ['', 70 + i])])])], 2);
    expect(pickOne.cols.concat().sort()).toEqual(['국어', '물리학', '화학']);
    const J = ['학반', '번호', '이름', '점수'];
    expect(readCaSheets([sheet([['1학년 11반 성적'], J, [11, 1, '가온별', 90]])], 1).rows.map((x) => x.id)).toEqual(['11101']);
    const two = readCaSheets([sheet([J, [11, 1, '가온별', 90], [12, 1, '나온별', 90]])], 1);
    expect([two.rows.map((x) => x.id), two.notes.join()]).toEqual([['10101', '10201'], expect.stringContaining('1학년 3반으로')]);
  });
  it('옆에 붙은 반별 평균 표, 구학번과 학번이 함께 있는 표, 반과 번호가 한 칸인 표', () => {
    const a = readCaSheets([sheet([['번호', '이름', '총점', '', '반', '평균'], [1, '가온별', 90, '', 1, 71], [2, '나래별', 80, '', 2, 72]], '1반')], 1);
    expect([a.rows.map((x) => x.id), a.cols]).toEqual([['10101', '10102'], ['총점']]);
    expect(readCaSheets([sheet([['구학번', '학번', '이름', '평균'], [10101, 20305, '가온별', 90]])], 2).rows.map((x) => x.id)).toEqual(['20305']);
    expect(readCaSheets([sheet([['반/번호', '이름', '평균'], ['3/12', '가온별', 90]])], 1).rows.map((x) => x.id)).toEqual(['10312']);
    expect(readCaSheets([sheet([['학반', '번호', '이름', '평균'], ['103', 12, '가온별', 90], ['1-4', 1, '나래별', 80]])], 1).rows.map((x) => x.id)).toEqual(['10312', '10401']);
    const c = readCaSheets([sheet([['번호', '이름', '점수'], [1, '가온별', 90], ['', '다온별', 55], ['번호', '이름', '점수'], [3, '', 55]], '1반')], 1);
    expect(c.bad.length).toBe(2);
  });
  it('나란한 표는 저마다 자기 제목의 반을 쓰고, 합친 학번 아래의 학년·반·번호를 읽는다', () => {
    const r = readCaSheets([sheet([['1학년 1반', '', '', '', '1학년 2반'], ['번호', '성명', '점수', '', '번호', '성명', '점수'], [1, '가온별', 90, '', 1, '다온별', 70], [2, '나래별', 80, '', 2, '라온별', 60]])], 1);
    expect(r.rows.map((x) => x.id).sort()).toEqual(['10101', '10102', '10201', '10202']);
    const h = readCaSheets([sheet([['학번', '학번', '학번', '성명', '국어'], ['학년', '반', '번호', '성명', '원점수'], [1, 3, 2, '가온별', 90]])], 1);
    expect([h.rows[0].id, h.cols]).toEqual(['10302', ['국어 원점수']]);
  });
  it('한 학생만 시트마다 점수가 다르면 칸을 나누지 않고 알리며, 글이 많아 뺀 칸도 알린다', () => {
    const l = ['가온별', '나래별', '다온별', '라온별'];
    const one = (x: number): (string | number)[][] => [['학번', '이름', '점수'], ...l.map((n, i) => [10101 + i, n, i ? 80 : x])];
    const r = readCaSheets([sheet(one(72), '1반'), sheet(one(99), '전체')], 1);
    expect(r.cols).toEqual(['점수']);
    expect(r.notes.join()).toContain('두 번 다르게');
    const t = readCaSheets([sheet([['학번', '이름', '점수', '세특'], [10101, '가온별', 90, '3'], [10102, '나래별', 80, '성실함'], [10103, '다온별', '결시', '우수함']])], 1);
    expect(t.cols).toEqual(['점수']);
    expect(t.notes.join()).toContain('세특');
  });
  it('학년·반·번호로 나뉜 칸, 두 줄 머리글, 반마다 나뉜 시트', () => {
    const r = readCaSheets(
      [
        sheet([['학년', '반', '번호', '성명', '국어', '국어', '석차'], ['학년', '반', '번호', '성명', '원점수', '등급', '석차'], [1, 1, 2, '가온별', 90, 1, '3/262']], '1반'),
        sheet([['번호', '이름', '국어 원점수'], [7, '나래별', 55]], '2반')
      ],
      1
    );
    expect(r.rows).toEqual([
      { id: '10102', name: '가온별', sc: { '국어 원점수': 90, '국어 등급': 1 } },
      { id: '10207', name: '나래별', sc: { '국어 원점수': 55 } }
    ]);
    expect(r.cols).toEqual(['국어 원점수', '국어 등급']);
  });
  it('잘못된 학번, 겹친 번호, 다른 학년, 결시를 조용히 넘기지 않는다', () => {
    const r = readCaSheets([sheet([['학번', '이름', '점수'], ['1011', '가온별', 1], ['10102', '나래별', '결시'], ['10102', '다온별', 2], ['20103', '라온별', 3], ['10102', '나래별', 5], ['10104', '', 9], ['10105', '마루별', 70], ['10106', '바다별', 71], ['10107', '사랑별', 72]])], 1);
    expect(r.rows.map((x) => x.id)).toEqual(['10102', '10105', '10106', '10107']);
    expect(r.bad.length).toBe(3);
    expect(r.notes.join()).toMatch(/숫자가 아닌 점수 1칸.*1학년이 아닌 학생 1명.*두 번 이상/);
  });
  it('신입생 파일: 수험 번호를 글자 그대로, 반이 없으면 반도 없다', () => {
    const r = readCaSheets([sheet([['수험 번호', '이름', '배치고사 점수'], ['0147', '가온별', 88], ['0032', '나래별', 91]])], 0);
    expect(r.rows).toEqual([{ name: '가온별', exam: '0147', sc: { '배치고사 점수': 88 } }, { name: '나래별', exam: '0032', sc: { '배치고사 점수': 91 } }]);
  });
  it('머리글이나 학생이 없으면 까닭을 알린다', () => {
    expect(readCaSheets([sheet([['가', '나'], ['1', '2']])], 1).bad[0]).toContain('머리글');
    expect(readCaSheets([sheet([['학번', '이름', '점수'], ['20101', '가온별', 3]])], 1).bad[0]).toContain('지금 1학년 학생이 없습니다');
  });
  it('진짜 엑셀 파일과 csv를 읽는다', async () => {
    const rows = demoRows(40);
    expect((await readCaFile(file('a.csv', demoCsv(rows)), 1)).rows).toEqual(rows);
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const s = wb.addWorksheet('성적');
    s.addRow(['학번', '이름', '평균', '국어']);
    rows.forEach((r) => s.addRow([Number(r.id), r.name, r.sc['평균'], r.sc['국어']]));
    const got = await readCaFile(file('a.xlsx', (await wb.xlsx.writeBuffer()) as ArrayBuffer), 1);
    expect(got.rows).toEqual(rows);
    await expect(readCaFile(file('a.pdf', ''), 1)).rejects.toThrow('엑셀');
  });
});

describe('새 반 엑셀', () => {
  const done = async (d: ICaDraft): Promise<ICaDraft> => ({ ...d, at: (await solveAll(d, 3))!.at.auto });
  it('새 학년도 바꾸기가 그대로 읽고, 신학번과 구학번이 한 명씩 이어진다', async () => {
    const d = { ...(await done(demoDraft())), careHow: 'same' as const };
    const wb = await loadWorkbook('a.xlsx', await buildCaBook([d]));
    expect(wb.worksheets.map((w) => w.name)).toEqual(['학생'].concat([1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((c) => `${c}반`)));
    const kinds = wb.worksheets.map((w) => detectKind(sheetToRows(w), w.name));
    expect(kinds).toEqual(['student'].concat(Array(10).fill(undefined)));
    const { list, issues } = readStudents(sheetToRows(wb.getWorksheet('학생')!));
    expect(issues).toEqual([]);
    const want = numbered(d, d.at!);
    expect(list.map((x) => [x.id, x.name, x.raw['구학번']])).toEqual(want.map((x) => [x.id, x.s.name, x.s.id]));
    // 점수, 떼기, 표시는 어디에도 없다
    const text = wb.worksheets.map((w) => sheetToRows(w).map((r) => r.join('|')).join('\n')).join('\n');
    expect(text).not.toMatch(/점수|평균|순위|떼|함께|분리|같은 반|챙길/);
    expect(text).not.toMatch(/\d\.\d/);
    // 반 시트의 학생을 모두 더하면 전체와 같다
    const each = wb.worksheets.slice(1).reduce((l: string[], w) => l.concat(sheetToRows(w).slice(2).map((r) => r[2])), []);
    expect(each.slice().sort()).toEqual(want.map((x) => x.id).sort());
  });
  it('직업반과 1순위 예외: 명단 엑셀을 읽고, 담당자용에만 예외가 보이며, 새 학년도 바꾸기가 3-11까지 읽는다', async () => {
    const rows = demoRows(262, 10, 2);
    // 명단은 학번과 이름만
    const ExcelJS = await loadExcelJS();
    const book = new ExcelJS.Workbook();
    const w = book.addWorksheet('직업반 명단');
    w.addRow(['학번', '이름']);
    const jobs = rows.filter((_, i) => i % 23 === 0);
    jobs.forEach((r) => w.addRow([Number(r.id), r.name]));
    const got = await readCaFile(file('직업반.xlsx', (await book.xlsx.writeBuffer()) as ArrayBuffer), 2);
    expect(got.rows.map((r) => [r.id, r.name])).toEqual(jobs.map((r) => [r.id, r.name]));
    expect(got.bad).toEqual([]);
    let d = putScores(emptyDraft(2027, 3), rows, ['평균', '국어'], 'a');
    d = putJob(setFrom(setFrom(d, 'g', { from: 1, to: 8 }), 's', { from: 9, to: 10 }), got.rows, 'b');
    const three = sideOf(d, 's').slice(0, 3).map((x) => x.k);
    const two = sideOf(d, 'j').slice(0, 2).map((x) => x.k);
    d = addGroup(addGroup(d, 1, three), 1, two);
    const o = (await offers(d, [], 5))!.list[0];
    d = { ...d, skip: o.pairs, at: o.at.auto };
    const plain = await loadWorkbook('a.xlsx', await buildCaBook([d]));
    expect(plain.worksheets.map((x) => x.name).slice(-1)).toEqual(['11반']);
    const { list, issues } = readStudents(sheetToRows(plain.getWorksheet('학생')!));
    expect(issues).toEqual([]);
    expect(list.filter((x) => x.id.slice(0, 3) === '311').map((x) => x.name)).toEqual(jobs.map((r) => r.name).sort((a, b) => a.localeCompare(b, 'ko')));
    const text = plain.worksheets.map((x) => sheetToRows(x).map((r) => r.join('|')).join('\n')).join('\n');
    expect(text).not.toMatch(/예외|순위|분리|평균/);
    const full = await loadWorkbook('a.xlsx', await buildCaBook([d], { full: true }));
    const parts = sheetToRows(full.getWorksheet('분리한 학생')!).slice(2);
    expect(parts.filter((x) => /담당자가 예외로 고른/.test(x[4])).length).toBe(2);
    const body = sheetToRows(full.getWorksheet('반별 성적')!).slice(2);
    expect(body.filter((x) => x[0] === '직업반').map((x) => [x[1], Number(x[2])])).toEqual([['11반', jobs.length]]);
    // 직업반 점수는 일반반 전체에 섞이지 않는다
    expect(Number(body.filter((x) => x[0] === '일반반' && x[1] === '전체')[0][2])).toBe(sideOf(d, 'g').length);
  });
  it('담당자용에는 반별 성적과 분리한 학생이 더 있고, 새 학년도 바꾸기는 그 시트를 명단으로 읽지 않는다', async () => {
    const base = demoDraft();
    const ks = base.list.filter((s) => s.side === 'g').map((s) => s.k);
    const twin = [ks[4], ks[30]];
    const d = await done({ ...base, careHow: 'apart', list: base.list.map((s) => (twin.indexOf(s.k) >= 0 ? { ...s, name: '문하늘' } : s)) });
    const plain = await loadWorkbook('a.xlsx', await buildCaBook([d]));
    const wb = await loadWorkbook('a.xlsx', await buildCaBook([d], { full: true }));
    const names = plain.worksheets.map((w) => w.name);
    expect(wb.worksheets.map((w) => w.name)).toEqual(['학생', '반별 성적', '분리한 학생'].concat(names.slice(1)));
    expect(wb.worksheets.map((w) => detectKind(sheetToRows(w), w.name))).toEqual(['student'].concat(Array(12).fill(undefined)));
    // 명단 시트는 나눠 줄 명단과 똑같다
    names.forEach((n) => expect(sheetToRows(wb.getWorksheet(n)!)).toEqual(sheetToRows(plain.getWorksheet(n)!)));
    expect(readStudents(sheetToRows(wb.getWorksheet('학생')!)).issues).toEqual([]);
    // 반별 성적: 화면의 숫자와 같다
    const r = report(d, d.at!);
    const s = wb.getWorksheet('반별 성적')!;
    expect(s.getRow(2).values).toEqual([undefined, '일반반·과중반', '새 반', '학생 수', '평균', '최고점', '최저점']);
    const body = sheetToRows(s).slice(2);
    expect(body.length).toBe(10 + 2 * 2);
    r.rows.forEach((x, i) => {
      const row = body.filter((y) => y[1] === `${x.c}반`)[0];
      expect(Number(row[2])).toBe(x.n);
      expect(Number(row[3])).toBeCloseTo(x.mean!, 1);
      expect([Number(row[4]), Number(row[5])]).toEqual([x.best, x.worst]);
      expect(i).toBeLessThan(10);
    });
    const g = body.filter((y) => y[0] === '일반반' && y[1] === '전체')[0];
    const v = d.list.filter((x) => x.side === 'g').map((x) => x.sc['평균']);
    expect([Number(g[2]), Number(g[4]), Number(g[5])]).toEqual([v.length, Math.max(...v), Math.min(...v)]);
    // 분리한 학생: 1순위, 2순위, 이름이 같은 학생
    const parts = apartRows(d);
    expect(parts.length).toBe(d.groups[1].length + d.groups[2].length + 1);
    expect(sheetToRows(wb.getWorksheet('분리한 학생')!).slice(2).map((x) => x.slice(0, 4))).toEqual(parts.map((x) => [x.kind, x.side, x.who, x.result]));
    const m = byKey(d);
    const [a, b] = d.groups[1][0];
    expect(parts[0]).toMatchObject({ kind: '1순위 반드시 분리', ok: true, result: '모두 다른 반', why: '' });
    expect(parts[0].who).toBe(`${m[a].name}(${m[a].id}) ${d.at![a]}반, ${m[b].name}(${m[b].id}) ${d.at![b]}반`);
    expect(parts[parts.length - 1]).toMatchObject({ kind: '이름이 같은 학생', side: '일반반', ok: true });
    // 같은 반(3순위)과 따로 챙길 학생은 담당자용에도 없다
    const text = ['반별 성적', '분리한 학생'].map((n) => sheetToRows(wb.getWorksheet(n)!).map((x) => x.join('|')).join('\n')).join('\n');
    expect(text).not.toMatch(/3순위|챙길|함께/);
    d.groups[3].concat([d.care]).forEach((l) => l.filter((k) => !pairsOf(d.groups[1].concat(d.groups[2], [twin])).some((p) => p.indexOf(k) >= 0)).forEach((k) => expect(text).not.toContain(m[k].id!)));
    expect(bookName([d], true)).toBe('2027학년도 2학년 새 반 명단(담당자용).xlsx');
    expect(bookName([d])).toBe('2027학년도 2학년 새 반 명단.xlsx');
  });
  it('담당자용: 못 지킨 2순위와 이름은 누가 몇 반에 같이 있는지와 까닭이 나온다', async () => {
    const base = demoDraft(60);
    const s = base.list.filter((x) => x.side === 's').map((x) => x.k);
    const d = await done({ ...base, groups: { 1: [], 2: [s.slice(0, 3)], 3: [] }, list: base.list.map((x) => (s.slice(3, 6).indexOf(x.k) >= 0 ? { ...x, name: '문가온' } : x)) });
    const [two, name] = apartRows(d);
    expect(two).toMatchObject({ kind: '2순위 되도록 분리', side: '과중반', ok: false });
    expect(two.result).toMatch(/^같은 (9|10)반: \S+\(\d{5}\), \S+\(\d{5}\)$/);
    expect(two.why).toContain('반 수보다 많아');
    expect(name).toMatchObject({ kind: '이름이 같은 학생', ok: false });
    expect(name.why).toContain('이름이 같은 학생이 반 수보다 많아');
  });
  it('담당자용에도 같은 반(3순위)과 따로 챙길 학생은 글이나 까닭으로 드러나지 않는다', async () => {
    const base = demoDraft(60);
    const s = base.list.filter((x) => x.side === 's').map((x) => x.k);
    const [a, b, c] = s;
    // 2순위이면서 3순위인 쌍: 1순위 때문에 같은 반이 될 수밖에 없다
    const both = apartRows(await done({ ...base, groups: { 1: [[a, c], [b, c]], 2: [[a, b]], 3: [[a, b]] }, care: [] }));
    expect(both[2]).toMatchObject({ kind: '2순위 되도록 분리', ok: false });
    expect(JSON.stringify(both)).not.toMatch(/3순위|챙길|두기로/);
    // 이름이 같은 네 명 가운데 셋을 따로 챙길 학생으로 같은 반에 둠: 줄이 없다
    const g = base.list.filter((x) => x.side === 'g').map((x) => x.k);
    const four = { ...base, groups: { 1: [], 2: [], 3: [] }, care: g.slice(0, 3), careHow: 'same' as const, list: base.list.map((x) => (g.slice(0, 4).indexOf(x.k) >= 0 ? { ...x, name: '문하늘' } : x)) };
    expect(apartRows(await done(four))).toEqual([]);
    // 다섯 명 가운데 둘만 같은 반에 두면 나머지 셋만 적는다
    const five = await done({ ...four, care: [], groups: { 1: [], 2: [], 3: [g.slice(0, 2)] }, list: base.list.map((x) => (g.slice(0, 5).indexOf(x.k) >= 0 ? { ...x, name: '문하늘' } : x)) });
    const [only] = apartRows(five);
    const m = byKey(five);
    expect(only.who.split(', ').length).toBe(3);
    g.slice(0, 2).forEach((k) => expect(only.who).not.toContain(m[k].id!));
    expect(only.ok).toBe(true);
    // 일부러 둔 학생과 같은 반이 된 학생이 있으면 '모두 다른 반'이라고 적지 않는다
    const at = { ...five.at! };
    at[g[2]] = at[g[0]];
    expect(apartRows({ ...five, at })).toEqual([]);
    // 점수 칸은 있어도 점수가 하나도 없으면 '반별 성적'을 넣지 않는다
    expect(hasScores(five)).toBe(true);
    expect(hasScores({ ...five, list: five.list.map((x) => ({ ...x, sc: {} })) })).toBe(false);
  });
  it('담당자용: 점수가 없거나, 등급이거나, 분리할 학생이 없거나, 목록을 지웠거나, 여러 학년이어도 만든다', async () => {
    const book = async (l: ICaDraft[]): Promise<Awaited<ReturnType<typeof loadWorkbook>>> => loadWorkbook('a.xlsx', await buildCaBook(l, { full: true, scores: true }));
    const base = await done({ ...demoDraft(60), groups: { 1: [], 2: [], 3: [] } });
    const none = await book([{ ...base, col: '' }]);
    expect(none.worksheets.map((w) => w.name).slice(0, 3)).toEqual(['학생', '분리한 학생', '1반']);
    expect(sheetToRows(none.getWorksheet('분리한 학생')!)[2][0]).toBe('분리한 학생이 없습니다.');
    const low = sheetToRows((await book([{ ...base, low: true }])).getWorksheet('반별 성적')!);
    expect(low[0][0]).toContain('낮을수록 잘한 점수');
    expect(Number(low[2][4])).toBeLessThan(Number(low[2][5]));
    const gone = wipeDraft(base);
    expect((await book([gone])).worksheets.map((w) => w.name)[1]).toBe('1반');
    const third = { ...(await done(demoDraft(100, 8))), grade: 3 as const };
    const wb = await book([third, base]);
    expect(wb.worksheets.map((w) => detectKind(sheetToRows(w), w.name)).filter((x) => !!x)).toEqual(['student']);
    const rows = sheetToRows(wb.getWorksheet('반별 성적')!);
    expect(rows[1][0]).toBe('학년');
    expect(Array.from(new Set(rows.slice(2).map((x) => x[0])))).toEqual(['새 2학년', '새 3학년']);
    expect(sheetToRows((await book([third, gone])).getWorksheet('분리한 학생')!).slice(2).every((x) => x[0] === '새 3학년')).toBe(true);
  });
  it('켰을 때만 점수 칸이 생긴다', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildCaBook([await done(demoDraft(60))], { scores: true }));
    expect(sheetToRows(wb.getWorksheet('학생')!)[0]).toEqual(['구학번', '이름', '신학번', '학년', '반', '번호', '점수']);
  });
  it('세 학년을 한 엑셀로 모으면 신입생은 구학번을 비우고 수험 번호를 글자로 둔다', async () => {
    let f = putStudents(emptyDraft(2027, 1), demoRows(60, 10, 0, 30), ['평균']);
    f = { ...setSide(setSide(f, f.list.slice(0, 40).map((s) => s.k), 'g'), f.list.slice(40).map((s) => s.k), 's'), range: { g: { from: 1, to: 2 }, s: { from: 3, to: 3 } } };
    const second = await done(demoDraft(100, 8));
    const wb = await loadWorkbook('a.xlsx', await buildCaBook([second, await done(f)]));
    const rows = sheetToRows(wb.getWorksheet('학생')!);
    expect(rows[0]).toEqual(['구학번', '이름', '신학번', '학년', '반', '번호', '수험 번호']);
    expect(rows.slice(1, 61).every((r) => r[0] === '' && /^\d{4}$/.test(r[6]) && r[3] === '1')).toBe(true);
    const r = readStudents(rows);
    expect(r.issues).toEqual([]);
    expect(r.list.length).toBe(160);
    expect(wb.worksheets.filter((w) => detectKind(sheetToRows(w), w.name)).length).toBe(1);
  });
});

/** 실제 Graph 클래스에 가짜 서버를 물린다 */
function fake(opts: { noPurge?: boolean } = {}): { g: Graph; calls: string[]; files: { [path: string]: { id: string; eTag: string; text: string } }; old: string[] } {
  const files: { [path: string]: { id: string; eTag: string; text: string } } = {};
  const calls: string[] = [];
  /** 지난 판(휴지통 포함)에 남은 글 */
  const old: string[] = [];
  let n = 0;
  const g = new Graph({ getToken: async () => 'x' });
  (g as unknown as { call: unknown }).call = async (m: string, u: string, body?: ArrayBuffer, headers?: { [k: string]: string }): Promise<unknown> => {
    calls.push(`${m} ${decodeURIComponent(u)}`);
    checkGraphUrl(u);
    if (u.indexOf('/me/drive?') === 0) return { id: 'D' };
    const path = /root:([^:?]+)/.exec(decodeURIComponent(u));
    const id = /\/items\/([^/?]+)/.exec(u);
    const at = path ? path[1] : Object.keys(files).filter((p) => !!id && files[p].id === id[1])[0];
    const f = at ? files[at] : undefined;
    if (/permanentDelete$/.test(u)) {
      if (opts.noPurge) throw new GraphError(403, '막힘', 'accessDenied');
      delete files[at];
      old.length = 0;
      return undefined;
    }
    if (m === 'DELETE') return void delete files[at];
    if (m === 'GET') {
      if (!f) throw new GraphError(404, '없음', 'itemNotFound');
      return /\/content/.test(u) ? Uint8Array.from(new TE().encode(f.text)).buffer : { id: f.id, eTag: f.eTag, name: at.split('/').pop() };
    }
    if (f && /conflictBehavior=fail/.test(u)) throw new GraphError(409, '이미 있음', 'nameAlreadyExists');
    if (f && headers && headers['If-Match'] && headers['If-Match'] !== f.eTag) throw new GraphError(412, '바뀜', 'preconditionFailed');
    if (f) old.push(f.text);
    files[at] = { id: f ? f.id : `I${++n}`, eTag: `"e${++n}"`, text: new TD().decode(new Uint8Array(body!)) };
    return { id: files[at].id, eTag: files[at].eTag };
  };
  return { g, calls, files, old };
}
const PATH = '/앱 자료/대진고 편의 기능/반 배정.json';

describe('반 배정 저장', () => {
  const full = async (): Promise<ICaFile> => {
    const d = demoDraft(60);
    const draft = { ...d, at: (await solveAll(d, 3))!.at.auto };
    return { v: 1, now: draft, from: 'a', saved: [{ id: 'a', name: '새 2학년', at: '2026-12-28T00:00:00Z', fixed: true, draft }] };
  };
  it('본인 원드라이브 한 파일에만 저장하고 그대로 다시 읽는다', async () => {
    const f = fake();
    const s = new CaStore(f.g);
    expect(await s.load()).toBeUndefined();
    const v = await full();
    await s.save(v);
    await s.save(v);
    expect(Object.keys(f.files)).toEqual([PATH]);
    expect(await new CaStore(f.g).load()).toEqual(v);
  });
  it('다른 창에서 먼저 저장했으면 덮어쓰지 않고, 읽을 수 없는 파일이면 멈춘다', async () => {
    const f = fake();
    const a = new CaStore(f.g);
    const b = new CaStore(f.g);
    await a.load();
    await b.load();
    await a.save({ ...emptyFile(), now: demoDraft(30) });
    await expect(b.save(emptyFile())).rejects.toBeInstanceOf(StoreConflictError);
    f.files[PATH].text = JSON.stringify({ v: 1, now: emptyDraft(2027), saved: [{ id: 'x', name: 'x', draft: { v: 9 } }] });
    await expect(new CaStore(f.g).load()).rejects.toThrow('읽을 수 없습니다');
  });
  it('성적과 떼기를 지우면 지난 판에도 남지 않고, 이어서 저장할 수 있다', async () => {
    const f = fake();
    const s = new CaStore(f.g);
    const v = await full();
    await s.load();
    await s.save(v);
    const clean: ICaFile = { v: 1, now: wipeDraft(v.now), from: 'a', saved: v.saved.map((x) => ({ ...x, draft: wipeDraft(x.draft) })) };
    expect(await s.wipe(clean)).toBe('gone');
    expect(Object.keys(f.files)).toEqual([PATH]);
    expect(f.files[PATH].text + f.old.join()).not.toContain('평균');
    expect(await new CaStore(f.g).load()).toEqual(clean);
    await s.save(clean);
  });
  it('완전히 지우는 길이 막히면 남을 수 있다고 알리고, 명단은 그대로다', async () => {
    const f = fake({ noPurge: true });
    const s = new CaStore(f.g);
    const v = await full();
    await s.load();
    await s.save(v);
    const clean: ICaFile = { v: 1, now: wipeDraft(v.now), saved: [] };
    expect(await s.wipe(clean)).toBe('left');
    expect(Object.keys(f.files)).toEqual([PATH]);
    expect(await new CaStore(f.g).load()).toEqual(clean);
  });
  it('지운 뒤 새로 쓰는 것이 막혀도 지우지 못했다고 하지 않고, 다시 저장하면 이어진다', async () => {
    const f = fake();
    const s = new CaStore(f.g);
    await s.load();
    await s.save(await full());
    const clean: ICaFile = { v: 1, now: wipeDraft((await full()).now), saved: [] };
    const call = f.g.call.bind(f.g);
    let gone = false;
    let down = true;
    f.g.call = (async (m: string, u: string, ...r: unknown[]) => {
      if (/permanentDelete/.test(u)) gone = true;
      else if (gone && down && m === 'PUT') throw new GraphError(503, 'x', '');
      return (call as (...a: unknown[]) => Promise<unknown>)(m, u, ...r);
    }) as typeof f.g.call;
    const how = await s.wipe(clean);
    expect(gone).toBe(true);
    expect(how === 'again' || how === 'gone').toBe(true);
    down = false;
    if (how === 'again') await s.save(clean);
    expect(f.files[PATH].text).not.toContain('평균');
    expect(await new CaStore(f.g).load()).toEqual(clean);
  });
  it('영구 삭제의 답만 끊겨도 명단이 사라지지 않는다', async () => {
    const f = fake();
    const s = new CaStore(f.g);
    await s.load();
    await s.save(await full());
    const clean: ICaFile = { v: 1, now: wipeDraft((await full()).now), saved: [] };
    const call = f.g.call.bind(f.g) as (...a: unknown[]) => Promise<unknown>;
    f.g.call = (async (m: string, u: string, ...r: unknown[]) => {
      const got = await call(m, u, ...r);
      if (/permanentDelete/.test(u)) throw new GraphError(504, '시간 초과', '');
      return got;
    }) as typeof f.g.call;
    expect(await s.wipe(clean)).toBe('gone');
    expect(await new CaStore(f.g).load()).toEqual(clean);
  });
  it('지우던 도중에 끊겨도 명단이 남아 있다', async () => {
    const f = fake();
    f.files[PATH.replace('반 배정', '반 배정 옮기는 중')] = { id: 'S', eTag: '"s"', text: JSON.stringify({ v: 1, now: wipeDraft(demoDraft(40)), saved: [] }) };
    const s = new CaStore(f.g);
    const got = await s.load();
    expect(got!.now.list.length).toBe(40);
    await s.save(got!);
    expect(Object.keys(f.files)).toContain(PATH);
  });
});
