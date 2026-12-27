jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { loadExcelJS } from './excelSplit';
import { IClassVol, IVol, blankVol, classView, hoursOf, sigOf, volsOfClass } from './volunteer';
import { NeisPick, NeisVolError, applyNeis, dupPairs, likeness, mergeDup, neisBook, neisDay, neisGroups, parseNeisVol, planNeis, readNeisVol } from './volunteerNeis';
import { neisSheet, NeisSample } from './volunteerNeis.testkit';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

/** 이름은 모두 지어낸 것 */
const NAMES = ['한가온', '한나래', '한다솜', '한라온', '한마루', '한바다'];
const roster = NAMES.map((name, i) => ({ id: `1040${i + 1}`, name }));
const by = { name: '담일', email: 't1@school.kr' };
const SCHOOL = '(학교)새솔고등학교';
const CLEAN = '학교 환경 보호 캠페인 활동, 학급 분리수거';
const SAMPLE: NeisSample[] = [
  [1, '한가온', '2026.03.09.(월)', '2026.07.22.(수)', '', '학급 서재 책 정리', SCHOOL, 6],
  [2, '한나래', '2026.06.16.(화)', '', '', '헌혈', '(학교)새솔혈액원', 4],
  [0, '', '2026.09.08.(화)', '', '', '헌혈', '(학교)새솔혈액원', 4],
  [3, '한다솜', '2026.09.08.(화)', '', '', '헌혈', '(학교)새솔혈액원', 4],
  [4, '한라온', '2026.03.09.(월)', '2026.12.18.(금)', '', CLEAN, SCHOOL, 10],
  [0, '', '2026.09.08.(화)', '', '', '헌혈', '(학교)새솔혈액원', 4],
  [0, '', '2026.09.12.(토)', '', '자율·자치활동', '책 나눔', '(개인)새솔구립도서관', 3]
];
const vol = (o: Partial<IVol>): IVol => ({ ...blankVol({ name: '김담당', email: 'k@school.kr' }), id: 'v1', name: '환경지킴이', at: '2026-03-02T00:00:00.000Z', from: '2026-03-09', to: '2026-12-18', hours: 10, place: SCHOOL, what: CLEAN, students: [{ id: '10404', name: '한라온' }], fixedAt: '2026-12-20T00:00:00.000Z', ...o });
const empty = (o: Partial<IClassVol> = {}): IClassVol => ({ acts: [], put: {}, ...o });
const bookOf = (rows: NeisSample[] = SAMPLE, wide: boolean = false): ReturnType<typeof neisBook> => neisBook(parseNeisVol(neisSheet(rows, { wide }), 'a.xlsx')!, '1-4', 2026, roster);
const NOW = '2026-12-27T00:00:00.000Z';
let n = 0;
const run = (rows: ReturnType<typeof bookOf>['rows'], school: IVol[], cv: IClassVol, picks: NeisPick | { [k: string]: NeisPick } = {}, skip: { [k: string]: boolean } = {}): ReturnType<typeof applyNeis> => {
  const ids: { [k: string]: string } = {};
  rows.forEach((r) => (ids[r.key] = ids[r.key] || `n${++n}`));
  const plan = planNeis(rows, school.concat(cv.acts), cv);
  const p = typeof picks === 'string' ? plan.asks.reduce((a: { [k: string]: NeisPick }, x) => ({ ...a, [x.key]: picks }), {}) : picks;
  return applyNeis(cv, { school, rows, picks: p, skip, ids, cls: '1-4', by, now: NOW });
};
/** 우리 반 화면이 세는 확정 시간 합계 */
const sum = (id: string, school: IVol[], cv: IClassVol): number =>
  volsOfClass(school, cv, '1-4').reduce((a, v) => {
    const s = v.students.filter((x) => x.id === id)[0];
    return a + (v.fixedAt && s ? hoursOf(v, s) || 0 : 0);
  }, 0);

describe('나이스 봉사활동 엑셀 읽기', () => {
  it('두 모양(합친 칸 없음 / 합친 칸·빈 줄)이 같은 내용으로 읽힌다', async () => {
    const make = async (wide: boolean): Promise<ArrayBuffer> => {
      const wb = new (await loadExcelJS()).Workbook();
      const ws = wb.addWorksheet('sheet1');
      neisSheet(SAMPLE, { wide }).forEach((r, i) => r.forEach((c, k) => c && (ws.getCell(i + 1, k + 1).value = /^\d+$/.test(c) ? Number(c) : c)));
      if (wide) {
        ws.mergeCells('E9:F9');
        ws.mergeCells('I9:M9');
        ws.mergeCells('B10:B11');
        ws.mergeCells('C10:C11');
      }
      return (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
    };
    const [a, b] = [await readNeisVol([{ name: 'a.xlsx', data: await make(false) }]), await readNeisVol([{ name: 'b.xlsx', data: await make(true) }])];
    expect(a[0]).toMatchObject({ cls: '1-4', year: 2026, span: { from: '2026-03-01', to: '2027-02-28' }, printed: '2026-12-27', bad: [] });
    expect(a[0].lines).toHaveLength(7);
    expect(b[0].lines).toEqual(a[0].lines);
    expect(a[0].lines[2]).toEqual({ num: 2, name: '한나래', from: '2026-09-08', to: '2026-09-08', h: 4, what: '헌혈', place: '(학교)새솔혈액원', kind: '학교', area: '' });
    expect(a[0].lines[6]).toMatchObject({ kind: '개인', area: '자율·자치활동' });
  });

  it('여러 쪽이라 제목이 되풀이돼도 이어 읽고, 못 읽은 줄은 줄 번호를 알린다', () => {
    const rows = neisSheet(SAMPLE.slice(0, 2)).concat(neisSheet([[0, '', '2026.09.08.(화)', '', '', '헌혈', SCHOOL, 4], [3, '한다솜', '2026.13.08.', '', '', '헌혈', SCHOOL, 4], [5, '한마루', '2026.09.08.', '', '', '헌혈', SCHOOL, 0]]));
    const f = parseNeisVol(rows)!;
    expect(f).toHaveLength(1);
    // 쪽이 바뀐 뒤 번호 없는 줄은 누구인지 알 수 없어 넣지 않고 알린다
    expect(f[0].lines).toHaveLength(2);
    expect(f[0].bad).toHaveLength(3);
  });

  it('쪽 아래 글·합계 줄·봉사 없는 학생 줄은 말없이 넘긴다', () => {
    const rows = neisSheet(SAMPLE.slice(0, 1));
    const blank = rows[4].map(() => '');
    const noVol = blank.slice();
    noVol[0] = '6';
    noVol[1] = '한바다';
    const f = parseNeisVol(rows.concat([noVol, blank, ['- 1 -'], ['합계', '', '', '', '', '', '', '6', '6']]))![0];
    expect(f.lines).toHaveLength(1);
    expect(f.bad).toEqual([]);
  });

  it('다른 반·다른 학년도·다른 엑셀이면 넣지 않고 까닭을 말한다', async () => {
    const f = parseNeisVol(neisSheet(SAMPLE))!;
    expect(() => neisBook(f, '1-5', 2026, roster)).toThrow('1학년 4반 것입니다');
    expect(() => neisBook(f, '1-4', 2027, roster)).toThrow('2026학년도 것입니다');
    expect(parseNeisVol([['번호', '성명', '출결'], ['1', '한가온', '결석']])).toBeUndefined();
    await expect(readNeisVol([{ name: 'a.xls', data: new ArrayBuffer(4) }])).rejects.toThrow('.xlsx로 저장');
    await expect(readNeisVol([{ name: 'a.hwp', data: new ArrayBuffer(4) }])).rejects.toThrow(NeisVolError);
    await expect(readNeisVol([{ name: 'a.xlsx', data: new ArrayBuffer(4) }])).rejects.toThrow('열지 못했습니다');
  });

  it('명단에 없는 학생은 빼서 알리고, 번호만 바뀐 학생은 이름으로 찾고, 똑같은 줄은 한 번만', () => {
    const b = bookOf([[9, '한바다', '2026.09.08.', '', '', '헌혈', SCHOOL, 4], [6, '없는이', '2026.09.08.', '', '', '헌혈', SCHOOL, 4], [1, '한가온', '2026.09.08.', '', '', '헌혈', SCHOOL, 4], [0, '', '2026.09.08.', '', '', '헌 혈', SCHOOL, 4]]);
    expect(b.rows.map((r) => r.id).sort()).toEqual(['10401', '10406']);
    expect(b.away).toEqual([{ num: 6, name: '없는이', count: 1 }]);
    expect(b.twice.map((t) => t.id)).toEqual(['10401']);
  });

  it('같은 기간 엑셀이 둘이면 나중 것만, 기간이 나뉜 엑셀이면 모두 쓴다', () => {
    const f = (rows: NeisSample[], o: Parameters<typeof neisSheet>[1], name: string): ReturnType<typeof parseNeisVol> => parseNeisVol(neisSheet(rows, o), name);
    const a = f(SAMPLE.slice(0, 2), {}, '옛것.xlsx')!;
    const b = f(SAMPLE.slice(1, 2), {}, '새것.xlsx')!;
    const one = neisBook(a.concat(b), '1-4', 2026, roster);
    expect(one.rows).toHaveLength(1);
    expect(one.old).toEqual(['옛것.xlsx']);
    const two = neisBook(f(SAMPLE.slice(0, 2), { to: '2026.08.31.' }, '1학기')!.concat(f(SAMPLE.slice(2, 4), { from: '2026.09.01.' }, '2학기')!.map((x) => ({ ...x, lines: x.lines }))), '1-4', 2026, roster);
    expect(two.old).toEqual([]);
    expect(two.rows.length).toBeGreaterThanOrEqual(3);
  });

  it('날짜와 비슷함', () => {
    expect([neisDay('2026.03.09.(월)'), neisDay('2026-3-9'), neisDay('2026.02.30.'), neisDay('헌혈')]).toEqual(['2026-03-09', '2026-03-09', '', '']);
    expect(likeness('학교 환경 보호 활동', '학교환경보호 활동.')).toBe(1);
    expect(likeness('환경지킴이', '학급 분리수거 활동')).toBeLessThan(0.5);
  });
});

describe('나이스 엑셀을 우리 반 활동으로', () => {
  it('빈 앱에 넣으면 활동으로 묶이고, 모두 나이스에 넣음', () => {
    const b = bookOf();
    const plan = planNeis(b.rows, [], empty());
    expect(plan.asks).toEqual([]);
    expect(neisGroups(plan, {}).map((g) => [g.row.from, g.students.length])).toEqual([['2026-03-09', 1], ['2026-03-09', 1], ['2026-06-16', 1], ['2026-09-08', 3], ['2026-09-12', 1]]);
    const { cv, made } = run(b.rows, [], empty());
    expect(made).toBe(5);
    const blood = cv.acts.filter((a) => a.from === '2026-09-08')[0];
    expect(blood).toMatchObject({ own: '1-4', name: '헌혈', hours: 4, kind: '학교', what: '헌혈', fixedAt: NOW, by });
    expect(blood.single).toBeUndefined();
    expect(cv.acts.filter((a) => a.from === '2026-09-12')[0]).toMatchObject({ single: true, kind: '개인', area: '자율·자치활동' });
    cv.acts.forEach((a) => expect(classView(a, '1-4', roster, cv.put)).toMatchObject({ state: 'done', xl: true }));
    expect(sum('10404', [], cv)).toBe(17);
  });

  it('같은 엑셀을 다시 넣으면 아무것도 늘지 않고 묻지도 않는다. 새로 생긴 줄만 들어간다', () => {
    const b = bookOf();
    const one = run(b.rows, [], empty()).cv;
    const again = run(b.rows, [], one);
    expect(again).toMatchObject({ made: 0, grown: 0 });
    expect(again.cv).toEqual(one);
    // 같은 날 헌혈한 학생이 한 명 더: 있던 활동에 더한다
    const more = bookOf(SAMPLE.concat([[5, '한마루', '2026.09.08.(화)', '', '', '헌혈', '(학교)새솔혈액원', 4]]));
    const grown = run(more.rows, [], one);
    expect(grown).toMatchObject({ made: 0, grown: 1 });
    expect(grown.cv.acts).toHaveLength(5);
    expect(grown.cv.acts.filter((a) => a.from === '2026-09-08')[0].students.map((s) => s.id)).toEqual(['10402', '10403', '10404', '10405']);
    expect(grown.cv.acts.every((a) => classView(a, '1-4', roster, grown.cv.put).state === 'done')).toBe(true);
  });

  it('한 활동에 시간이 다른 학생이 있으면 학생마다 적는다', () => {
    const b = bookOf([[1, '한가온', '2026.05.01.', '', '', '청소', SCHOOL, 2], [2, '한나래', '2026.05.01.', '', '', '청소', SCHOOL, 3]]);
    const { cv } = run(b.rows, [], empty());
    expect(cv.acts).toHaveLength(1);
    expect(cv.acts[0].students.map((s) => hoursOf(cv.acts[0], s))).toEqual([2, 3]);
  });

  it('담당 선생님이 이미 올린 활동과 똑같으면 넣지 않고 넣음 표시만', () => {
    const v = vol({});
    const b = bookOf();
    const plan = planNeis(b.rows, [v], empty());
    expect(plan.asks).toEqual([]);
    expect(plan.same.map((x) => [x.vol.id, x.students.length])).toEqual([['v1', 1]]);
    const { cv } = run(b.rows, [v], empty());
    expect(cv.acts.some((a) => a.what === CLEAN)).toBe(false);
    expect(classView(v, '1-4', roster, cv.put).state).toBe('done');
    expect(sum('10404', [v], cv)).toBe(17);
  });

  it('같은 학생·같은 날짜면 글씨가 아주 달라도 묻는다. 같은 봉사: 하나만 남고, 시간이 다르면 나이스에서 고치라고 나온다', () => {
    const v = vol({ what: '교내 꽃밭 가꾸기', hours: 8 });
    const b = bookOf();
    const plan = planNeis(b.rows, [v], empty());
    expect(plan.asks).toHaveLength(1);
    expect(plan.asks[0]).toMatchObject({ sameDay: true, list: [{ h: 10, app: 8 }] });
    // 정하지 않으면 저장하지 않는다
    expect(() => run(b.rows, [v], empty(), {})).toThrow(NeisVolError);
    const { cv } = run(b.rows, [v], empty(), 'same');
    expect(cv.acts.some((a) => a.what === CLEAN)).toBe(false);
    const view = classView(v, '1-4', roster, cv.put);
    expect(view.changed[0].diff).toEqual([{ label: '시간', old: '10시간', now: '8시간' }]);
    // 같은 엑셀을 다시 넣어도 다시 묻지 않는다
    expect(planNeis(b.rows, [v].concat(cv.acts), cv)).toMatchObject({ asks: [], fresh: [] });
    // 나이스에서 고친 뒤 받은 엑셀이면 끝난다
    const fixed = bookOf(SAMPLE.map((r) => (r[5] === CLEAN ? ([4, '한라온', r[2], r[3], '', '교내 꽃밭 가꾸기', SCHOOL, 8] as NeisSample) : r)));
    expect(classView(v, '1-4', roster, run(fixed.rows, [v], cv).cv.put).state).toBe('done');
  });

  it('다른 봉사로 고르면 따로 들어가고, 다시 묻지 않는다', () => {
    const v = vol({ what: '교내 꽃밭 가꾸기' });
    const b = bookOf();
    const { cv } = run(b.rows, [v], empty(), 'new');
    expect(cv.acts.filter((a) => a.what === CLEAN)).toHaveLength(1);
    expect(planNeis(b.rows, [v].concat(cv.acts), cv).asks).toEqual([]);
    expect(dupPairs([v], cv, roster)).toEqual([]);
  });

  it('같은 날 두 가지를 했고 하나가 이미 똑같이 있으면 나머지는 묻지 않는다', () => {
    const v = vol({ from: '2026-09-08', to: '2026-09-08', hours: 4, what: '헌혈', place: '새솔혈액원', students: [{ id: '10403', name: '한다솜' }] });
    const b = bookOf([[3, '한다솜', '2026.09.08.', '', '', '헌혈', '(학교)새솔혈액원', 4], [0, '', '2026.09.08.', '', '', '책 정리', SCHOOL, 2]]);
    expect(planNeis(b.rows, [v], empty())).toMatchObject({ asks: [], fresh: [{ what: '책 정리' }] });
  });

  it('담임이 먼저 적은 우리 반 활동: 빈칸이던 활동은 나이스 내용으로 채워 확정, 날짜가 다르면 나이스 내용으로 바꾼다', () => {
    const draft = vol({ id: 'o1', own: '1-4', name: '헌혈', from: '', to: '', hours: undefined, what: '', fixedAt: undefined, students: [{ id: '10403', name: '한다솜' }] });
    const old = vol({ id: 'o2', own: '1-4', name: '우리 반 환경지킴이', what: CLEAN, to: '2026-07-22', students: [{ id: '10404', name: '한라온' }, { id: '10405', name: '한마루' }] });
    const start = empty({ acts: [draft, old], put: { o2: { '10404': { at: NOW, v: 'x', n: '한라온', sig: sigOf(old, old.students[0]) } } } });
    const b = bookOf(SAMPLE.slice(3, 5));
    expect(planNeis(b.rows, start.acts, start).asks.map((a) => [a.vol.id, a.sameDay])).toEqual([['o1', false], ['o2', false]]);
    const { cv } = run(b.rows, [], start, 'same');
    expect(cv.acts.filter((a) => a.id === 'o1')[0]).toMatchObject({ from: '2026-09-08', to: '2026-09-08', hours: 4, what: '헌혈', place: '(학교)새솔혈액원', fixedAt: NOW });
    expect(cv.acts.filter((a) => a.id === 'o2')[0].students.map((s) => s.id)).toEqual(['10405']);
    expect(cv.put.o2).toBeUndefined();
    expect(sum('10404', [], cv)).toBe(10);
    expect(cv.acts.filter((a) => a.id !== 'o2').every((a) => classView(a, '1-4', roster, cv.put).state === 'done')).toBe(true);
  });

  it('우리 반 활동의 시간이 나이스와 다르면(같은 봉사) 나이스 시간으로 맞춘다. 다른 학생 시간은 그대로', () => {
    const own = vol({ id: 'o1', own: '1-4', from: '2026-09-08', to: '2026-09-08', hours: 2, what: '헌혈하기', place: '새솔혈액원', students: [{ id: '10403', name: '한다솜' }, { id: '10405', name: '한마루' }] });
    const { cv } = run(bookOf(SAMPLE.slice(3, 4)).rows, [], empty({ acts: [own] }), 'same');
    expect(cv.acts).toHaveLength(1);
    expect(cv.acts[0].students.map((s) => hoursOf(cv.acts[0], s))).toEqual([4, 2]);
    expect(cv.acts[0].what).toBe('헌혈하기');
  });

  it('체크를 끈 활동은 넣지 않고, 미리 본 뒤 기록이 바뀌면 저장하지 않는다', () => {
    const b = bookOf();
    const key = b.rows.filter((r) => r.what === CLEAN)[0].key;
    expect(run(b.rows, [], empty(), {}, { [key]: true }).cv.acts.some((a) => a.what === CLEAN)).toBe(false);
    expect(() => run(b.rows, [vol({ what: '교내 꽃밭 가꾸기' })], empty(), {})).toThrow('기록이 바뀌었습니다');
  });

  it('원래 기록은 건드리지 않는다(다시 읽어 얹을 때 쓰므로)', () => {
    const start = empty({ acts: [vol({ id: 'o1', own: '1-4' })], put: { o1: {} } });
    const before = JSON.stringify(start);
    run(bookOf().rows, [], start);
    expect(JSON.stringify(start)).toBe(before);
  });
});

describe('엑셀로 먼저 넣은 뒤 담당 선생님이 같은 봉사를 올렸을 때', () => {
  const b = bookOf();
  const mine = run(b.rows, [], empty()).cv;
  const later = vol({ id: 's9', name: '사랑의 헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, what: '헌혈 봉사', students: [{ id: '10402', name: '한나래' }, { id: '10403', name: '한다솜' }, { id: '10405', name: '한마루' }] });

  it('확정되면 겹친 학생을 알려 주고, 합치면 하나만 남고 넣음 표시가 옮겨 간다', () => {
    expect(dupPairs([{ ...later, fixedAt: undefined }], mine, roster)).toEqual([]);
    const d = dupPairs([later], mine, roster);
    expect(d).toHaveLength(1);
    expect(d[0]).toMatchObject({ sameDay: true, both: false });
    expect(d[0].list.map((x) => x.id)).toEqual(['10402', '10403']);
    const cv = mergeDup(mine, d[0], '담일', NOW);
    expect(cv.acts.filter((a) => a.from === '2026-09-08')[0].students.map((s) => s.id)).toEqual(['10404']);
    const view = classView(later, '1-4', roster, cv.put);
    expect(view).toMatchObject({ put: 2, changed: [] });
    expect(view.groups[0].students.map((s) => s.id)).toEqual(['10405']);
    expect(sum('10403', [later], cv)).toBe(4);
    expect(dupPairs([later], cv, roster)).toEqual([]);
    // 합친 뒤 같은 엑셀을 다시 넣어도 묻지 않는다
    expect(planNeis(b.rows, [later].concat(cv.acts), cv)).toMatchObject({ asks: [], fresh: [] });
  });

  it('모두 옮겨 가면 우리 반 활동은 없어진다. 다른 봉사로 정한 짝은 다시 나오지 않는다', () => {
    const d = dupPairs([{ ...later, students: later.students.concat([{ id: '10404', name: '한라온' }]) }], mine, roster)[0];
    const cv = mergeDup(mine, d, '담일', NOW);
    expect(cv.acts.some((a) => a.from === '2026-09-08')).toBe(false);
    expect(dupPairs([later], { ...mine, apart: { [d.key]: true } }, roster)).toEqual([]);
  });

  it('날짜가 같아도 겹치는 학생이 없으면 알리지 않는다', () => {
    expect(dupPairs([{ ...later, students: [{ id: '10405', name: '한마루' }] }], mine, roster)).toEqual([]);
  });
});
