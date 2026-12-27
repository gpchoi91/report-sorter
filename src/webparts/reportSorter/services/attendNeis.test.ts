// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as TD, TextEncoder as TE } from 'util';
import type * as ExcelJSType from 'exceljs';
import { IAttend, attendByStudent, attendProblems, attendRows, putAttendAll, readAttendRows, spanText } from './attend';
import { fillAttendXmls, periodTexts } from './attendDocs';
import { SICK_FORM } from './attendFillForms';
import { INeisFile, INeisStudent, matchNeis, neisDate, neisJoined, neisKind, neisPapers, neisPeriods, neisState, readNeisFiles, readNeisRows, reuseKeys } from './attendNeis';
import { loadExcelJS } from './excelSplit';
import { loadJSZip } from './zip';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
const book = async (): Promise<ExcelJSType.Workbook> => new (await loadExcelJS()).Workbook();

// 나이스에서 받은 엑셀 세 가지와 같은 모양을 지어낸 이름으로 만든다
const ALL = '조회,1교시,2교시,3교시,4교시,5교시,6교시,7교시,종례,';
type Line = [string, number | '', string, string, string, string];
const DAYS: Line[] = [
  ['2026.12.02(수)', 3, '노을찬', '질병조퇴', '4교시,5교시,6교시,종례,', '장염'],
  ['2026.12.23(수)', 7, '마한별', '미인정지각', '조회,', ''],
  ['2026.12.01(화)', 9, '봄가람', '미인정지각', '조회,', ''],
  ['2026.12.17(목)', '', '', '', '', ''],
  ['2026.12.21(월)', 12, '하늘빛', '질병결석', ALL, '두통 및 구토'],
  ['2026.12.07(월)', 15, '윤서리', '질병조퇴', '5교시,6교시,7교시,종례,', '감기'],
  ['2026.12.21(월)', '', '', '질병결석', ALL, '']
];
const HEAD = ['일자', '번호', '성명', '출결구분', '결시교시', '사유'];
const students: INeisStudent[] = ([[3, '노을찬'], [7, '마한별'], [9, '봄가람'], [12, '하늘빛'], [15, '윤서리'], [20, '한아을']] as [number, string][]).map(([num, name]) => ({ id: `103${num < 10 ? '0' : ''}${num}`, num, name }));
const CLS = { grade: 1, cls: 3, year: 2026 };

const save = async (wb: ExcelJSType.Workbook): Promise<ArrayBuffer> => (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
/** ① 화면의 표만: 같은 학생의 같은 값은 세로로 합침, 날짜 뒤에 점 */
async function gridBook(lines: Line[] = DAYS): Promise<ArrayBuffer> {
  const wb = await book();
  const ws = wb.addWorksheet('empty0');
  ws.addRow(HEAD);
  lines.forEach((l) => ws.addRow([l[0].replace('(', '.('), String(l[1]), l[2], l[3], l[4], l[5]].map((v) => (v === '' ? null : v))));
  lines.forEach((l, i) => {
    if (l[1] !== '' || i === 0) return;
    [2, 3].forEach((c) => ws.mergeCells(i + 1, c, i + 2, c));
    if (!l[3]) [4, 5, 6].forEach((c) => ws.mergeCells(i + 1, c, i + 2, c));
    else if (!l[5]) ws.mergeCells(i + 1, 6, i + 2, 6);
  });
  return save(wb);
}
/** ② 인쇄 모양: 가로로도 합치고 쪽 번호·학교 이름 줄이 있음 */
async function printBook(): Promise<ArrayBuffer> {
  const wb = await book();
  const ws = wb.addWorksheet('sheet1');
  ws.getCell('B6').value = '1학년 3반 월별 출결 현황';
  ws.mergeCells('B6:E6');
  const cols = ['B', 'C', 'D', 'E', 'G', 'J'];
  const wide: { [c: string]: string } = { E: 'F', G: 'I', J: 'N' };
  [HEAD as (string | number)[]].concat(DAYS).forEach((l, i) => {
    const r = 8 + i;
    l.forEach((v, k) => v !== '' && (ws.getCell(`${cols[k]}${r}`).value = v));
    const up = i > 0 && l[1] === '';
    if (up) ['C', 'D'].forEach((c) => ws.mergeCells(`${c}${r - 1}:${c}${r}`));
    ['E', 'G', 'J'].forEach((c, k) => {
      const joined = up && l[3 + k] === '';
      if (joined) ws.unMergeCells(`${c}${r - 1}`);
      ws.mergeCells(`${c}${joined ? r - 1 : r}:${wide[c]}${r}`);
    });
  });
  ws.getCell('F18').value = '1 / 1';
  ws.mergeCells('F18:G18');
  ws.getCell('I18').value = '가상고등학교';
  ws.mergeCells('I18:N18');
  return save(wb);
}
/** ③ 인쇄 모양의 자료만: 합친 칸 없이 앞줄과 같은 칸은 비어 있음 */
async function plainBook(lines: Line[] = DAYS, cls: string = '1학년 3반'): Promise<ArrayBuffer> {
  const wb = await book();
  const ws = wb.addWorksheet('sheet1');
  ws.getCell('I1').value = '2026.12.27.';
  ws.getCell('B2').value = '월별 출결 현황';
  ws.getCell('A3').value = `${cls} 월별 출결 현황`;
  ws.addRow(HEAD);
  lines.forEach((l) => ws.addRow(l.map((v) => (v === '' ? null : v))));
  ws.addRow([null, null, null, null, '1 / 1', null, '가상고등학교']);
  return save(wb);
}
const read = async (...l: [string, ArrayBuffer][]): Promise<INeisFile[]> => {
  const r = await readNeisFiles(l.map(([name, data]) => ({ name, data })));
  expect(r.failed).toEqual([]);
  return r.files;
};
const said = (l: IAttend[]): string => l.map((a) => `${a.name} ${a.code} ${a.from.slice(5)} ${spanText(a)} ${a.what}(${a.reason})`).join(' / ');

it('날짜와 출결구분 읽기', () => {
  expect(['2026.12.02(수)', '2026.12.02.(수)', '2026. 2. 3.', '2026-12-02', '2026.02.30(월)', '1 / 1', ''].map(neisDate)).toEqual(['2026-12-02', '2026-12-02', '2026-02-03', '2026-12-02', '', '', '']);
  expect(neisKind('출석인정결석')).toEqual({ code: '출석인정', what: '결석' });
  expect(neisKind('미인정지각')).toEqual({ code: '미인정', what: '지각' });
  expect(neisKind('인정 조퇴')).toEqual({ code: '출석인정', what: '조퇴' });
  expect(neisKind('출결구분')).toBeUndefined();
});

it('세 가지 모양이 모두 같은 내용으로 읽히고, 셋을 함께 넣어도 한 번만 들어간다', async () => {
  const books: [string, ArrayBuffer][] = [['표.xlsx', await gridBook()], ['인쇄.xlsx', await printBook()], ['자료.xlsx', await plainBook()]];
  const one = await Promise.all(books.map((b) => read(b)));
  const want = [
    '노을찬 질병 12-02 4교시부터 조퇴(장염)',
    '마한별 미인정 12-23 조회만 지각()',
    '봄가람 미인정 12-01 조회만 지각()',
    '봄가람 미인정 12-17 조회만 지각()',
    '하늘빛 질병 12-21 1일 결석(두통 및 구토)',
    '윤서리 질병 12-07 5교시부터 조퇴(감기)',
    '윤서리 질병 12-21 1일 결석(감기)'
  ].join(' / ');
  one.forEach((f) => {
    const m = matchNeis(f, students, CLS);
    expect(m.bad).toEqual([]);
    expect(said(neisPapers(m.days, false).map((p) => p.list[0]))).toBe(want);
  });
  // ③ 모양만 비어 있는 사유를 앞줄에서 짐작한다
  expect(one.map((f) => matchNeis(f, students, CLS).days.filter((d) => d.guess).length)).toEqual([0, 0, 1]);
  const all = matchNeis(await read(...books), students, CLS);
  expect(all.days).toHaveLength(7);
  expect(all.same).toBe(14);
  expect(all.days.some((d) => d.guess)).toBe(false);
  expect(all.bad).toEqual([]);
});

it('합친 칸이 있는 모양에서 빈 사유는 정말 빈칸이다(앞줄 사유를 붙이지 않음)', () => {
  const rows = [HEAD, ['2026.12.07(월)', '15', '윤서리', '질병조퇴', '5교시,종례,', '감기'], ['2026.12.21(월)', '15', '윤서리', '질병결석', ALL, '']];
  expect(readNeisRows(rows, true)!.rows.map((r) => r.reason)).toEqual(['감기', '']);
  // 번호와 이름이 따로 적힌 줄이면 합친 칸이 없는 모양에서도 앞줄과 잇지 않는다
  expect(readNeisRows(rows, false)!.rows.map((r) => r.reason)).toEqual(['감기', '']);
});

it('구분까지 모두 빈 줄은 앞줄과 같은 줄이라 사유도 확실하다', () => {
  const r = readNeisRows([HEAD, ['2026.12.01(화)', '9', '봄가람', '질병결석', ALL, '독감'], ['2026.12.02(수)', '', '', '', '', ''], ['2026.12.09(수)', '', '', '질병조퇴', '5교시,종례,', '']], false)!;
  expect(r.rows.map((x) => `${x.what} ${x.reason} ${(x.guess || []).join()}`)).toEqual(['결석 독감 ', '결석 독감 ', '조퇴 독감 사유']);
  // 짐작한 줄 다음의 빈 줄도 짐작이다
  expect(readNeisRows([HEAD, ['2026.12.01(화)', '9', '봄가람', '질병조퇴', '5교시,', '감기'], ['2026.12.02(수)', '', '', '질병결석', ALL, ''], ['2026.12.03(목)', '', '', '', '', '']], false)!.rows.map((x) => (x.guess || []).join())).toEqual(['', '사유', '사유']);
});

it('쪽이 바뀌어 머리글이 다시 나와도, 칸 차례가 달라도 읽는다', () => {
  const rows = [HEAD, ['2026.12.01(화)', '9', '봄가람', '질병지각', '조회,1교시,2교시,', '감기'], ['', '', '', '', '1 / 2', ''], ['번호', '성명', '일자', '출결구분', '결시교시', '사유'], ['', '', '2026.12.03(목)', '', '', '']];
  const r = readNeisRows(rows, false)!;
  expect(r.bad).toEqual([]);
  expect(r.rows.map((x) => `${x.name} ${x.date} ${x.what} ${x.periods.join()}`)).toEqual(['봄가람 2026-12-01 지각 1,2', '봄가람 2026-12-03 지각 1,2']);
});

it('이어진 결석은 한 건이 되고(주말·공휴일 건너뜀), 쉬는 날이 아닌 날이 비면 나뉜다', () => {
  const day = (d: string, reason: string = '독감'): Line => [d, 20, '한아을', '출석인정결석', ALL, reason];
  const file = (l: Line[]): INeisFile[] => [{ name: 'a', ...readNeisRows([HEAD].concat(l.map((x) => x.map(String))), false)! }];
  // 12/24 목, 12/25 금 성탄절, 12/28 월, 12/30 수
  const days = matchNeis(file([day('2026.12.30(수)'), day('2026.12.24(목)'), day('2026.12.28(월)')]), students, CLS).days;
  const [p] = neisPapers(days, true);
  expect(p.list.map((a) => `${a.from}~${a.to} ${a.days}`)).toEqual(['2026-12-24~2026-12-28 2', '2026-12-30~2026-12-30 1']);
  expect(neisPapers(days, false)).toHaveLength(2);
  // 사유가 다르면 다른 신고서
  expect(neisPapers(matchNeis(file([day('2026.12.01(화)'), day('2026.12.02(수)', '장염')]), students, CLS).days, true)).toHaveLength(2);
  // 달이 다르면 다른 신고서(이어진 결석은 첫날의 달)
  expect(neisPapers(matchNeis(file([day('2026.11.03(화)'), day('2026.12.02(수)')]), students, CLS).days, true)).toHaveLength(2);
  expect(neisPapers(matchNeis(file([day('2026.11.30(월)'), day('2026.12.01(화)')]), students, CLS).days, true).map((x) => x.list[0].days)).toEqual([2]);
});

it('우리 반이 아니거나 학년도가 다르거나 명단에 없으면 넣지 않고 까닭을 알린다', async () => {
  expect(matchNeis(await read(['다른 반.xlsx', await plainBook(DAYS, '1학년 4반')]), students, CLS)).toMatchObject({ days: [], bad: [expect.stringContaining('1학년 4반 파일')] });
  const m = matchNeis(
    await read(['a.xlsx', await plainBook([['2026.02.03(화)', 3, '노을찬', '질병결석', ALL, ''], ['2026.12.03(목)', 30, '없는이', '질병결석', ALL, ''], ['2026.12.04(금)', 3, '노을찬', '알수없음', ALL, '']])]),
    students,
    CLS
  );
  expect(m.days).toEqual([]);
  expect(m.bad.join('\n')).toMatch(/2026학년도 출결이 아니라/);
  expect(m.bad.join('\n')).toMatch(/30번 없는이: 지금 우리 반 명단에 없는/);
  expect(m.bad.join('\n')).toMatch(/'알수없음'을 알아볼 수 없습니다/);
});

it('번호가 바뀐 학생은 이름으로, 같은 이름은 번호로 찾는다', () => {
  const f = (num: number, name: string): INeisFile[] => [{ name: 'a', ...readNeisRows([HEAD, ['2026.12.02(수)', String(num), name, '질병결석', ALL, '']], true)! }];
  expect(matchNeis(f(4, '노을찬'), students, CLS).days[0].id).toBe('10303');
  const twins = students.concat({ id: '10321', num: 21, name: '노을찬' });
  expect(matchNeis(f(21, '노을찬'), twins, CLS).days[0].id).toBe('10321');
  expect(matchNeis(f(5, '노을찬'), twins, CLS).bad[0]).toContain('같은 이름의 학생이 여럿');
});

it('엑셀이 아니거나 표가 없으면 까닭을 알리고, 압축 파일 안의 엑셀도 읽는다', async () => {
  const zip = new (await loadJSZip())();
  zip.file('12월.xlsx', await gridBook());
  zip.file('메모.txt', 'x');
  const wb = await book();
  wb.addWorksheet('a').addRow(['학번', '이름']);
  const r = await readNeisFiles([
    { name: '모음.zip', data: await zip.generateAsync({ type: 'arraybuffer' }) },
    { name: '명단.xlsx', data: await save(wb) },
    { name: '깨짐.xlsx', data: new Uint8Array([1, 2, 3]).buffer as ArrayBuffer },
    { name: '옛것.xls', data: new ArrayBuffer(4) }
  ]);
  expect(r.files.map((f) => f.name)).toEqual(['12월.xlsx']);
  expect(r.failed.map((f) => f.name)).toEqual(['명단.xlsx', '깨짐.xlsx', '옛것.xls']);
  expect(r.failed[0].why).toContain('출결 표를 찾지 못했습니다');
});

const F = (name: string, ...l: string[][]): INeisFile => ({ name, ...readNeisRows([HEAD, ...l], true)! });
const line = (d: string, num: number, name: string, kind: string, times: string, reason: string): string[] => [`2026.12.${d}(수)`, String(num), name, kind, times, reason];
it('나이스에서 고쳐 다시 받은 엑셀을 함께 넣으면 나중 것을 쓰고 달라진 것을 알린다', () => {
  const a = F('a', line('02', 3, '노을찬', '질병조퇴', '5교시,6교시,종례,', '감기'));
  const b = F('b', line('02', 3, '노을찬', '질병조퇴', '6교시,종례,', '독감'));
  const m = matchNeis([a, b], students, CLS);
  expect(said(neisPapers(m.days, true)[0].list)).toBe('노을찬 질병 12-02 6교시부터 조퇴(독감)');
  expect(m.same).toBe(0);
  expect(m.bad.join()).toContain('나중 엑셀대로');
  // 조퇴를 결석으로 고친 것: 둘 다 들어가지 않는다
  const c = F('c', line('02', 3, '노을찬', '질병결석', ALL, '독감'));
  const n = matchNeis([a, c], students, CLS);
  expect(n.days.map((d) => d.what)).toEqual(['결석']);
  expect(n.bad.join()).toContain('넣지 않았습니다');
  expect(matchNeis([c, a], students, CLS).days.map((d) => d.what)).toEqual(['조퇴']);
  // 날짜를 고친 것: 앞 엑셀에만 있는 같은 달 줄은 넣지 않고 알린다. 다른 달은 그대로
  const d3 = F('d', line('03', 3, '노을찬', '질병조퇴', '5교시,6교시,종례,', '감기'));
  const nov = F('n', ['2026.11.04(수)', '3', '노을찬', '질병조퇴', '5교시,', '감기']);
  const k = matchNeis([nov, a, d3], students, CLS);
  expect(k.days.map((d) => d.date)).toEqual(['2026-11-04', '2026-12-03']);
  expect(k.bad.join()).toContain('나중 엑셀에는 없어');
});

it('한 엑셀에 시트가 여럿이면 서로 다른 달력처럼 모두 넣는다', () => {
  const s1 = { ...F('a', line('02', 3, '노을찬', '질병조퇴', '5교시,', '감기')), book: 1 };
  const s2 = { ...F('a', line('09', 7, '마한별', '질병조퇴', '5교시,', '감기')), book: 1 };
  const m = matchNeis([s1, s2], students, CLS);
  expect(m.days).toHaveLength(2);
  expect(m.bad).toEqual([]);
});

it('하루에 구분이 다른 결과 둘은 따로 들어간다', () => {
  const m = matchNeis([F('a', line('02', 3, '노을찬', '질병결과', '2교시,', '보건실'), line('02', 3, '노을찬', '미인정결과', '5교시,', ''))], students, CLS);
  // 결시교시만 있는 줄도 앞줄에 이어 읽고, 사유가 다르면 둘 다 적는다
  const two = readNeisRows([HEAD, line('02', 3, '노을찬', '질병결과', '2교시,', '두통'), ['', '', '', '', '5교시,', '복통'], ['', '', '', '', '1 / 1', '가상고등학교']], false)!;
  expect(matchNeis([{ name: 'a', ...two }], students, CLS).days.map((d) => `${d.periods.join()} ${d.reason}`)).toEqual(['2,5 두통, 복통']);
  expect(m.days.map((d) => `${d.code} ${d.periods.join()}`).sort()).toEqual(['미인정 5', '질병 2']);
  expect(m.bad).toEqual([]);
});

it('이름이 같은 다른 번호의 학생(전출생)을 남은 학생에게 붙이지 않는다', () => {
  const m = matchNeis([F('a', line('02', 3, '노을찬', '질병조퇴', '5교시,', '감기'), line('03', 21, '노을찬', '미인정결석', ALL, ''))], students, CLS);
  expect(m.days).toHaveLength(1);
  expect(m.bad.join()).toContain('이름이 같은 다른 번호의 학생');
});

it('이름이 빈 줄 다음의 빈 줄을 앞 학생에게 붙이지 않는다', () => {
  const r = readNeisRows([HEAD, line('02', 3, '노을찬', '질병결석', ALL, '감기'), line('03', 4, '', '미인정결석', ALL, ''), ['2026.12.04(금)', '', '', '', '', '']], false)!;
  expect(r.rows).toHaveLength(1);
  expect(r.bad).toHaveLength(2);
});

it('기록에 있는 결석과 이어지는 결석을 알리고, 저장 때 같은 건은 그 기록번호를 쓴다', () => {
  const [p] = neisPapers(matchNeis([F('a', line('02', 3, '노을찬', '질병결석', ALL, '독감'))], students, CLS).days, true);
  const rec = { ...p.list[0], key: 'k', from: '2026-11-30', to: '2026-12-01', days: 2 };
  expect(neisJoined(p, [rec])).toBe(rec);
  expect(neisJoined(p, [{ ...rec, to: '2026-11-30' }])).toBeUndefined();
  expect(reuseKeys([{ ...p.list[0], key: 'old' }], [{ ...p.list[0], key: 'new' }])[0].key).toBe('old');
  expect(neisPeriods('1~3교시')).toEqual([1, 2, 3]);
  expect(neisPeriods('조회,2,3교시,')).toEqual([2, 3]);
});

it('이미 기록에 있는 것과 기록과 다른 것을 가린다', () => {
  const days = matchNeis([{ name: 'a', ...readNeisRows([HEAD].concat(DAYS.map((l) => l.map(String))), false)! }], students, CLS).days;
  const [no, , , , ha, yo] = days;
  const rec = (d: (typeof days)[0], o: Partial<IAttend>): IAttend => ({ ...neisPapers([d], false)[0].list[0], key: 'k', ...o });
  expect(neisState(no, []).state).toBe('new');
  expect(neisState(no, [rec(no, {})]).state).toBe('have');
  expect(neisState(no, [rec(no, { p: 5 })]).state).toBe('differ');
  expect(neisState(no, [rec(no, { code: '미인정' })]).state).toBe('differ');
  // 같은 날 지각 기록은 조퇴와 함께 있을 수 있다
  expect(neisState(no, [rec(no, { what: '지각', p: 1 })]).state).toBe('new');
  // 여러 날 결석 기록 안의 하루
  expect(neisState(ha, [rec(ha, { from: '2026-12-18', to: '2026-12-22', days: 3 })]).state).toBe('have');
  expect(neisState(yo, [rec(yo, { what: '결석', p: 1 })]).state).toBe('differ');
});

it('조회만 늦은 지각과 종례만 빠진 조퇴가 신고서와 기록에 그대로 남는다', () => {
  const l = neisPapers(matchNeis([{ name: 'a', ...readNeisRows([HEAD, ['2026.12.02(수)', '3', '노을찬', '질병지각', '조회,', ''], ['2026.12.03(목)', '3', '노을찬', '질병조퇴', '종례,', '']], true)! }], students, CLS).days, true)[0].list;
  expect(periodTexts(l).지각).toEqual(['2026년 12월 2일 ( 조회 )까지']);
  expect(periodTexts(l).조퇴).toEqual(['2026년 12월 3일 ( 종례 )부터']);
  const back = readAttendRows(attendRows({ list: putAttendAll([], l.map((a, i) => ({ ...a, key: `k${i}` }))), rest: [] })).list;
  expect(back.map((a) => `${a.what} ${a.p} ${spanText(a)}`).sort()).toEqual(['조퇴 0 종례만', '지각 0 조회만']);
});

it('교시 칸이 비면 교시를 골라야 하는 신고서로 알린다', () => {
  const days = matchNeis([{ name: 'a', ...readNeisRows([HEAD, ['2026.12.02(수)', '3', '노을찬', '질병조퇴', '', ''], ['2026.12.03(목)', '3', '노을찬', '질병결석', '', '']], true)! }], students, CLS).days;
  expect(neisPapers(days, false).map((p) => (attendProblems(p.list) || { text: '' }).text)).toEqual(['빠진 교시를 골라 주세요.', '']);
  expect(periodTexts(neisPapers(days, false)[0].list).조퇴).toEqual(['2026년 12월 2일 (     )교시부터']);
});

it('여러 학생 신고서를 한 파일에: 학생마다 새 쪽, 이름과 번호가 섞이지 않는다', async () => {
  const form = await (await (await loadJSZip()).loadAsync(SICK_FORM, { base64: true })).file('Contents/section0.xml')!.async('string');
  const days = matchNeis([{ name: 'a', ...readNeisRows([HEAD].concat(DAYS.map((l) => l.map(String))), false)! }], students, CLS).days.filter((d) => d.code === '질병');
  const sets = neisPapers(days, true).map((p) => ({ list: p.list, info: { grade: 1, cls: 3, num: Number(p.list[0].id.slice(-2)), teacher: '봄가람', seal: { png: 'x', w: 10, h: 10 } } }));
  const xml = fillAttendXmls(form, sets);
  // 한 반 모두(30벌)여도 표 번호가 겹치지 않는다
  const big = (fillAttendXmls(form, Array.from({ length: 30 }, () => sets[0])).match(/<hp:tbl id="\d+"/g) || []).map(String);
  expect(big.length).toBe(new Set(big).size);
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  expect(doc.getElementsByTagName('parsererror')).toHaveLength(0);
  expect((xml.match(/pageBreak="1"/g) || []).length).toBe(sets.length - 1);
  expect((xml.match(/<hp:secPr /g) || []).length).toBe(1);
  expect((xml.match(/<hp:pic /g) || []).length).toBe(sets.length);
  const names = (xml.match(/성명 : {2}[가-힣]+/g) || []).map((t) => t.replace(/.*\s/, ''));
  expect(names).toEqual(['노을찬', '하늘빛', '윤서리']);
  // 표와 그림 번호가 겹치지 않는다
  [/<hp:tbl id="\d+"/g, /<hp:pic id="\d+"/g].forEach((re) => {
    const ids = (xml.match(re) || []).map(String);
    expect(ids.length).toBe(new Set(ids).size);
  });
});

it('기록을 학생별로 모은다', () => {
  const l = neisPapers(matchNeis([{ name: 'a', ...readNeisRows([HEAD].concat(DAYS.map((x) => x.map(String))), false)! }], students, CLS).days, false).map((p) => p.list[0]);
  expect(attendByStudent(l.reverse()).map((g) => `${g.name} ${g.sum}`)).toEqual(['노을찬 질병 조퇴 1번', '마한별 미인정 지각 1번', '봄가람 미인정 지각 2번', '하늘빛 질병 결석 1일', '윤서리 질병 결석 1일, 질병 조퇴 1번']);
});
