jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { loadExcelJS } from './excelSplit';
import { IClassVol, IVol, blankVol, classView, hoursOf, sigOf, volsOfClass } from './volunteer';
import { NeisPick, NeisVolError, applyNeis, dupPairs, likeness, mergeDup, neisBook, neisDay, neisGroups, parseNeisVol, planNeis, readNeisVol, renumber } from './volunteerNeis';
import { loadJSZip } from './zip';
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
const SPANS = [{ from: '2026-03-01', to: '2027-02-28' }];
const NOW = '2026-12-27T00:00:00.000Z';
let n = 0;
const run = (rows: ReturnType<typeof bookOf>['rows'], school: IVol[], cv: IClassVol, picks: NeisPick | { [k: string]: NeisPick } = {}, skip: { [k: string]: boolean } = {}): ReturnType<typeof applyNeis> => {
  const ids: { [k: string]: string } = {};
  rows.forEach((r) => (ids[r.key] = ids[r.key] || `n${++n}`));
  let p: { [k: string]: NeisPick } = typeof picks === 'string' ? {} : picks;
  // 물음마다 같은 답을 고른다(고르면 다음 물음이 나올 수 있다)
  for (let i = 0; typeof picks === 'string' && i < 20; i++)
    planNeis(rows, school.concat(cv.acts), cv, p, SPANS).asks.forEach((x) => (p = { ...p, [x.key]: p[x.key] || picks }));
  return applyNeis(cv, { school, rows, spans: SPANS, picks: p, skip, ids, cls: '1-4', by, now: NOW });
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
    // 쪽이 바뀐 뒤 번호 없는 첫 줄은 앞쪽 마지막 학생의 것
    expect(f[0].lines.map((l) => l.name)).toEqual(['한가온', '한나래', '한나래']);
    expect(f[0].bad).toHaveLength(2);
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


  it('압축해서 넣어도 안의 엑셀을 읽고, 엑셀이 없거나 깨진 압축은 까닭을 알린다', async () => {
    const wb = new (await loadExcelJS()).Workbook();
    const ws = wb.addWorksheet('sheet1');
    neisSheet(SAMPLE).forEach((r, i) => r.forEach((c, k) => c && (ws.getCell(i + 1, k + 1).value = /^\d+$/.test(c) ? Number(c) : c)));
    const JSZip = await loadJSZip();
    const x = (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
    const zip = new JSZip();
    zip.file('봉사/1학년 4반.xlsx', x);
    zip.file('설명.txt', '안내');
    const data = (await zip.generateAsync({ type: 'arraybuffer' })) as ArrayBuffer;
    const [a, b] = [await readNeisVol([{ name: '봉사활동 내역.zip', data }]), await readNeisVol([{ name: 'a.xlsx', data: x }])];
    expect(a.length).toBe(1);
    expect(a[0].lines).toEqual(b[0].lines);
    const none = new JSZip();
    none.file('설명.txt', '안내');
    await expect(readNeisVol([{ name: 'b.zip', data: (await none.generateAsync({ type: 'arraybuffer' })) as ArrayBuffer }])).rejects.toThrow('엑셀이 없습니다');
    await expect(readNeisVol([{ name: 'c.zip', data: new ArrayBuffer(4) }])).rejects.toThrow('열지 못했습니다');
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
    expect(neisGroups(plan.fresh).map((g) => [g.row.from, g.students.length])).toEqual([['2026-03-09', 1], ['2026-03-09', 1], ['2026-06-16', 1], ['2026-09-08', 3], ['2026-09-12', 1]]);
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
    expect(planNeis(b.rows, start.acts, start).asks.map((a) => [a.vol.id, a.sameDay])).toEqual([['o2', false], ['o1', false]]);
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
    expect(() => run(b.rows, [vol({ what: '교내 꽃밭 가꾸기' })], empty(), {})).toThrow('기록이 바뀌어');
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

describe('1회차 점검에서 고친 것', () => {
  const sums = (school: IVol[], cv: IClassVol): number[] => roster.map((r) => sum(r.id, school, cv));
  const own = (o: Partial<IVol>): IVol => vol({ own: '1-4', by, ...o });
  const one = (who: number, from: string, what: string, h: number, place: string = SCHOOL, to: string = ''): NeisSample => [who, NAMES[who - 1], from, to, '', what, place, h];

  it('내용에 다른 학년 반이 적혀 있어도 그 뒤 줄이 빠지지 않는다', () => {
    const b = bookOf([one(1, '2026.05.01.', '청소', 2), one(2, '2026.05.01.', '2026학년도 1학년 7반 교실 환경 정화', 2), one(3, '2026.05.01.', '청소', 2)]);
    expect(b.rows.map((r) => r.id)).toEqual(['10401', '10402', '10403']);
  });

  it('쪽마다 시트가 나뉜 엑셀도 모두 읽는다', async () => {
    const wb = new (await loadExcelJS()).Workbook();
    [one(1, '2026.05.01.', '청소', 2), one(2, '2026.05.01.', '청소', 2)].forEach((x, k) => {
      const ws = wb.addWorksheet(`sheet${k}`);
      neisSheet([x]).forEach((r, i) => r.forEach((c, j) => c && (ws.getCell(i + 1, j + 1).value = c)));
    });
    const b = neisBook(await readNeisVol([{ name: 'a.xlsx', data: (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer }]), '1-4', 2026, roster);
    expect(b.rows).toHaveLength(2);
    expect(b.old).toEqual([]);
  });

  it('엑셀 두 줄이 앱의 기록 하나와 함께 맞춰지지 않는다: 하나만 묻고 나머지는 새로 들어간다', () => {
    const b = bookOf([one(1, '2026.09.08.', '청소', 2), one(1, '2026.09.08.', '헌혈', 3)]);
    const a = own({ id: 'o1', name: '가꾸기', what: '가꾸기', from: '2026-09-08', to: '2026-09-08', hours: 5, students: [{ id: '10401', name: '한가온' }] });
    const plan = planNeis(b.rows, [a], empty({ acts: [a] }));
    expect(plan.asks).toHaveLength(1);
    expect(plan.fresh).toHaveLength(1);
    expect(sum('10401', [], run(b.rows, [], empty({ acts: [a] }), 'same').cv)).toBe(5);
    // 담당 활동 둘과 엑셀 두 줄: 시간이 같은 것끼리 짝이 된다
    const S = [2, 3].map((h) => vol({ id: `s${h}`, name: `일${h}`, what: `일${h}`, from: '2026-09-08', to: '2026-09-08', hours: h, students: [{ id: '10401', name: '한가온' }] }));
    const r = run(b.rows, S, empty(), 'same').cv;
    expect(S.map((v) => classView(v, '1-4', roster, r.put).state)).toEqual(['done', 'done']);
    expect(r.acts).toEqual([]);
  });

  it('날짜가 같은 줄과 다른 줄이 한 활동을 두고 다퉈도 멈추거나 빠지지 않는다', () => {
    const b = bookOf([one(1, '2026.03.09.', '급식 질서 지도', 6, SCHOOL, '2026.12.18.'), one(1, '2026.09.01.', '환경 보호 캠페인', 4)]);
    const a = own({ id: 'o1', students: [{ id: '10401', name: '한가온' }] });
    ['same', 'new'].forEach((k) => {
      const { cv } = run(b.rows, [], empty({ acts: [a] }), k as NeisPick);
      expect(sum('10401', [], cv)).toBe(k === 'same' ? 10 : 20);
    });
  });

  it("비슷한 기록이 둘이면 '다른 봉사'로 고른 뒤 나머지도 이어서 묻는다", () => {
    const b = bookOf([one(1, '2026.09.08.', '헌혈', 4)]);
    const acts = ['a', 'b'].map((x) => own({ id: x, name: `헌혈 ${x}`, what: `헌혈 ${x}`, from: '2026-09-08', to: '2026-09-08', hours: 4, students: [{ id: '10401', name: '한가온' }] }));
    const cv = empty({ acts });
    const first = planNeis(b.rows, acts, cv).asks;
    expect(first).toHaveLength(1);
    const next = planNeis(b.rows, acts, cv, { [first[0].key]: 'new' });
    expect(next.asks).toHaveLength(2);
    expect(next.left).toBe(1);
  });

  it('엑셀에서 옛것이 된 기록이 남아 있으면 겹침을 알린다', () => {
    const v1 = run(bookOf([one(1, '2026.09.08.', '헌혈', 4)]).rows, [], empty()).cv;
    const S = vol({ id: 's1', name: '사랑의 헌혈', what: '헌혈 봉사 참여', from: '2026-09-08', to: '2026-09-08', hours: 3, students: [{ id: '10401', name: '한가온' }] });
    const v2 = run(bookOf([one(1, '2026.09.08.', '헌혈 봉사 참여', 3)]).rows, [S], v1).cv;
    const d = dupPairs([S], v2, roster);
    expect(d).toHaveLength(1);
    expect(sum('10401', [S], mergeDup(v2, d[0], '담일', NOW))).toBe(3);
  });

  it('나이스에서 날짜를 고친 뒤 다시 넣으면 바뀐 것인지 묻고, 지운 것은 알려 준다', () => {
    const v1 = run(bookOf([one(1, '2026.09.08.', '헌혈', 4), one(2, '2026.05.01.', '청소', 2)]).rows, [], empty()).cv;
    const b = bookOf([one(1, '2026.09.09.', '헌혈', 4)]);
    const plan = planNeis(b.rows, v1.acts, v1, {}, SPANS);
    expect(plan.asks).toMatchObject([{ moved: true, sameDay: false }]);
    expect(plan.gone.map((x) => x.s.id)).toEqual(['10402']);
    const { cv } = run(b.rows, [], v1, 'same');
    expect(sums([], cv).slice(0, 2)).toEqual([4, 2]);
    expect(cv.acts.map((a) => a.from).sort()).toEqual(['2026-05-01', '2026-09-09']);
    // 조회 기간 밖의 기록은 사라진 것으로 보지 않는다
    expect(planNeis([], v1.acts, v1, {}, [{ from: '2026-09-01', to: '2027-02-28' }]).gone.map((x) => x.s.id)).toEqual(['10401']);
  });

  it('이름만 같은 다른 학생(전출)의 봉사를 우리 반 학생에게 넣지 않는다. 번호 없이 다른 이름만 있는 줄도', () => {
    const b = bookOf([[9, '한라온', '2026.05.01.', '', '', '청소', SCHOOL, 6], one(4, '2026.05.01.', '청소', 4), [0, '한나래', '2026.05.02.', '', '', '청소', SCHOOL, 2]]);
    expect(b.rows.map((r) => [r.id, r.h])).toEqual([['10404', 4]]);
    expect(b.away).toEqual([{ num: 9, name: '한라온', count: 1 }]);
    expect(b.bad).toHaveLength(1);
  });

  it('적어 두기만 한 활동의 학생 가운데 일부만 엑셀에 있으면 그 학생만 떼어 확정한다', () => {
    const draft = own({ id: 'o1', name: '꽃밭 가꾸기', what: '꽃밭 가꾸기', from: '2026-09-08', to: '2026-09-08', hours: undefined, fixedAt: undefined, certs: [{ name: 'c', url: 'https://x/c', at: '' }], students: [{ id: '10401', name: '한가온' }, { id: '10402', name: '한나래' }] });
    const { cv } = run(bookOf([one(1, '2026.09.08.', '헌혈', 4)]).rows, [], empty({ acts: [draft] }), 'same');
    expect(sum('10401', [], cv)).toBe(4);
    expect(cv.acts.filter((a) => a.id === 'o1')[0]).toMatchObject({ what: '꽃밭 가꾸기', students: [{ id: '10402' }] });
    // 모두 옮겨 가면 확인서도 따라간다(장소가 서로 달라 활동이 둘로 나뉨)
    const all = run(bookOf([one(1, '2026.09.08.', '헌혈', 4, '(학교)갑'), one(2, '2026.09.08.', '헌혈', 4, '(학교)을')]).rows, [], empty({ acts: [draft] }), 'same').cv;
    expect(all.acts.map((a) => a.place).sort()).toEqual(['(학교)갑', '(학교)을']);
    expect(all.acts.some((a) => (a.certs || []).length === 1)).toBe(true);
    all.acts.forEach((a) => expect(classView(a, '1-4', roster, all.put).state).toBe('done'));
  });

  it("지운 활동을 엑셀로 다시 넣으면 '나이스에서 지워 주세요'가 남지 않는다", () => {
    const b = bookOf([one(1, '2026.09.08.', '헌혈', 4)]);
    const v1 = run(b.rows, [], empty()).cv;
    const { cv } = run(b.rows, [], { ...v1, acts: [] });
    expect(Object.keys(cv.put)).toEqual([cv.acts[0].id]);
  });

  it('학교/개인이나 영역구분이 다르면 한 활동으로 묶지 않는다', () => {
    const b = bookOf([one(1, '2026.05.01.', '책 정리', 2, '(학교)새솔도서관'), one(2, '2026.05.01.', '책 정리', 2, '(개인)새솔도서관'), [3, '한다솜', '2026.05.01.', '', '이웃돕기활동', '책 정리', '(개인)새솔도서관', 2]]);
    const { cv } = run(b.rows, [], empty());
    expect(cv.acts.map((a) => [a.kind, a.area, a.students.length])).toEqual([['학교', '', 1], ['개인', '', 1], ['개인', '이웃돕기활동', 1]]);
  });

  it("담당이 빈칸으로 둔 활동에 '같은 봉사'로 정한 뒤, 담당이 채워 확정해도 고치라고 하지 않는다", () => {
    const S = vol({ id: 's1', name: '헌혈', from: '', to: '', hours: undefined, place: '', what: '', fixedAt: undefined, students: [{ id: '10401', name: '한가온' }] });
    const { cv } = run(bookOf([one(1, '2026.09.08.', '헌혈', 4)]).rows, [S], empty(), 'same');
    const done = { ...S, from: '2026-09-08', to: '2026-09-08', hours: 4, place: SCHOOL, what: '사랑의 헌혈', fixedAt: NOW };
    expect(classView(done, '1-4', roster, cv.put).state).toBe('done');
    expect(classView({ ...done, hours: 3 }, '1-4', roster, cv.put).changed).toHaveLength(1);
  });

  it('번호가 바뀐 학생이 두 엑셀에 다른 번호로 있어도 한 번만 넣고, 겹치는 기간은 나중 엑셀을 따른다', () => {
    const f = (rows: NeisSample[], o: Parameters<typeof neisSheet>[1], name: string): NonNullable<ReturnType<typeof parseNeisVol>> => parseNeisVol(neisSheet(rows, o), name)!;
    const b = neisBook(
      f([[9, '한라온', '2026.05.01.', '', '', '청소', SCHOOL, 4], [9, '한라온', '2026.09.08.', '', '', '헌혈하기', SCHOOL, 4]], { to: '2026.09.30.' }, 'a').concat(f([one(4, '2026.09.08.', '헌혈', 4)], { from: '2026.09.01.' }, 'b')),
      '1-4',
      2026,
      roster
    );
    expect(b.rows.map((r) => [r.id, r.what])).toEqual([['10404', '청소'], ['10404', '헌혈']]);
  });

  it('나이스 안에 같은 날짜 봉사가 두 건이면 둘 다 넣되 알려 준다', () => {
    const b = bookOf([one(1, '2026.09.08.', '헌혈', 4), [0, '', '2026.09.08.', '', '', '사랑의 헌혈 참여', SCHOOL, 4]]);
    expect(b.close).toMatchObject([{ id: '10401', what: ['헌혈', '사랑의 헌혈 참여'] }]);
    const { cv } = run(b.rows, [], empty());
    expect(sum('10401', [], cv)).toBe(8);
    // 엑셀에 서로 다른 줄로 있으니 앱에서 다시 묻지 않는다
    expect(dupPairs([], cv, roster)).toEqual([]);
  });

  it('엑셀로 넣은 뒤 담임이 손으로 같은 봉사를 또 적어도 알린다', () => {
    const { cv } = run(bookOf([one(1, '2026.09.08.', '헌혈', 4)]).rows, [], empty());
    const hand = own({ id: 'h1', name: '적십자', what: '헌혈 참여', from: '2026-09-08', to: '2026-09-08', hours: 4, students: [{ id: '10401', name: '한가온' }] });
    const both = { ...cv, acts: cv.acts.concat([hand]) };
    const d = dupPairs([], both, roster);
    expect(d).toHaveLength(1);
    expect(d[0].drop.id).toBe('h1');
    expect(sum('10401', [], mergeDup(both, d[0], '담일', NOW))).toBe(4);
  });

  it('정식 이름으로 적힌 활동도 같은 학생으로 본다', () => {
    const r2 = [{ id: '10401', name: '메이플', formalName: 'MAPLE TESTNAME' }];
    const b = neisBook(parseNeisVol(neisSheet([[1, 'Maple Testname', '2026.09.08.', '', '', '헌혈', SCHOOL, 4]]))!, '1-4', 2026, r2);
    expect(b.rows[0]).toMatchObject({ id: '10401', name: '메이플' });
    const S = vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 3, students: [{ id: '10401', name: 'MAPLE TESTNAME' }] });
    const { cv } = run(b.rows, [S], empty(), 'same');
    expect(classView(S, '1-4', r2, cv.put)).toMatchObject({ removed: [], groups: [], changed: [{ diff: [{ label: '시간' }] }] });
  });

  it('짧은 활동은 끝난 날만 달라도 묻는다', () => {
    const S = vol({ id: 's1', name: '축제', what: '축제 운영', from: '2026-09-08', to: '2026-09-09', students: [{ id: '10401', name: '한가온' }] });
    expect(planNeis(bookOf([one(1, '2026.09.08.', '행사 안내', 4)]).rows, [S], empty()).asks).toHaveLength(1);
  });

  it('무작위로 섞어도: 두 번 넣어도 그대로이고, 합계가 나이스와 같다', () => {
    let seed = 7;
    const rnd = (k: number): number => (seed = (seed * 1103515245 + 12345) % 2147483648) % k;
    for (let t = 0; t < 150; t++) {
      const rows: NeisSample[] = [];
      NAMES.forEach((name, i) => {
        for (let k = 0; k < rnd(4); k++) rows.push([i + 1, name, `2026.0${3 + rnd(3)}.0${1 + rnd(3)}.`, '', '', ['헌혈', '교실 청소', '책 정리', '헌혈 참여'][rnd(4)], rnd(5) ? SCHOOL : '(개인)도서관', 1 + rnd(3)]);
      });
      const b = bookOf(rows);
      const want = roster.map((r) => b.rows.filter((x) => x.id === r.id).reduce((a, x) => a + x.h, 0));
      const S = [0, 1].map((k) => vol({ id: `s${k}`, name: ['헌혈', '교실 청소'][k], what: ['헌혈', '교실 청소'][k], from: `2026-0${3 + rnd(3)}-0${1 + rnd(3)}`, to: '', hours: 1 + rnd(3), students: roster.filter(() => rnd(2) > 0).map((r) => ({ id: r.id, name: r.name })) }));
      const mine = own({ id: 'o1', name: '책 정리', what: '책 정리', from: '2026-04-02', to: '2026-04-02', hours: 2, students: roster.filter(() => rnd(2) > 0).map((r) => ({ id: r.id, name: r.name })), fixedAt: rnd(2) ? NOW : undefined });
      const start = empty({ acts: mine.students.length ? [mine] : [] });
      const pick: NeisPick = rnd(2) ? 'same' : 'new';
      const { cv } = run(b.rows, S, start, pick);
      // 나이스에 넣은 표시의 시간 합계는 언제나 엑셀과 같다(빠지거나 두 번 들어간 줄 없음)
      const got = roster.map((r) => Object.keys(cv.put).reduce((a, k) => a + ((cv.put[k][r.id] || { sig: { h: 0 } }).sig.h || 0), 0));
      expect(got).toEqual(want);
      const again = run(b.rows, S, cv);
      expect(again).toMatchObject({ made: 0, grown: 0 });
      expect(again.cv).toEqual(cv);
      // 새로 만든 활동은 모두 '넣음'
      cv.acts.filter((a) => a.id !== 'o1').forEach((a) => expect(classView(a, '1-4', roster, cv.put).state).toBe('done'));
    }
  });
});

describe('2회차 점검에서 고친 것', () => {
  const st = (n1: number, h?: number): IVol['students'][0] => ({ id: `1040${n1}`, name: NAMES[n1 - 1], ...(h ? { h } : {}) });
  const day = (o: Partial<IVol>): IVol => vol({ own: '1-4', by, from: '2026-09-08', to: '2026-09-08', hours: 4, name: '헌혈', what: '헌혈', students: [st(1)], ...o });
  const one = (who: number, what: string, h: number): NeisSample => [who, NAMES[who - 1], '2026.09.08.', '', '', what, SCHOOL, h];

  it('같은 값이면 남길 쪽이 목록 차례에 따라 바뀌지 않는다', () => {
    const a = day({ id: 'a', name: '교실 청소', what: '교실 청소' });
    const b = day({ id: 'b', name: '책 정리', what: '책 정리', at: '2026-03-03T00:00:00.000Z' });
    [[a, b], [b, a]].forEach((acts) => expect(dupPairs([], empty({ acts }), roster)[0].keep.id).toBe('a'));
  });

  it('적어 두기만 한 활동: 똑같은 학생만 떼어 확정하고, 나머지 학생은 확정되지 않는다. 모두 있으면 그 자리에서 확정', () => {
    const draft = day({ id: 'o1', fixedAt: undefined, students: [st(1), st(2), st(3)] });
    const { cv } = run(bookOf([one(1, '헌혈', 4)]).rows, [], empty({ acts: [draft] }));
    expect([1, 2, 3].map((k) => sum(`1040${k}`, [], cv))).toEqual([4, 0, 0]);
    expect(cv.acts.filter((a) => a.id === 'o1')[0]).toMatchObject({ students: [st(2), st(3)] });
    const all = run(bookOf([one(1, '헌혈', 4), one(2, '헌혈', 4), one(3, '헌혈', 3)]).rows, [], empty({ acts: [draft] }), 'same').cv;
    expect(all.acts).toHaveLength(1);
    expect(all.acts[0].id).toBe('o1');
    expect([1, 2, 3].map((k) => sum(`1040${k}`, [], all))).toEqual([4, 4, 3]);
    expect(classView(all.acts[0], '1-4', roster, all.put).state).toBe('done');
    // 시간이 비어 있던 학생이 있어도 있는 학생은 센다
    const blank = day({ id: 'o1', fixedAt: undefined, hours: undefined, students: [st(1, 4), st(2)] });
    expect(sum('10401', [], run(bookOf([one(1, '헌혈', 4)]).rows, [], empty({ acts: [blank] })).cv)).toBe(4);
  });

  it('확인서에서 정하지 않은 학생이 남은 활동은 비어도 지우지 않는다', () => {
    const draft = day({ id: 'o1', fixedAt: undefined, look: ['1-4 9번 모르는이'] });
    const { cv } = run(bookOf([one(1, '헌혈 참여', 4)]).rows, [], empty({ acts: [draft] }), 'same');
    expect(cv.acts.filter((a) => a.id === 'o1')[0]).toMatchObject({ look: ['1-4 9번 모르는이'], students: [] });
    expect(sum('10401', [], cv)).toBe(4);
  });

  it('이름과 내용이 엇갈려 비슷해도 어느 쪽에서 보나 같게 견준다', () => {
    const o = day({ id: 'o1', name: '환경지킴이', what: '교실 청소', from: '2026-03-09', to: '2026-12-18' });
    const s1 = vol({ id: 's1', name: '교실 청소', what: '급식 질서 지도', from: '2026-04-01', students: [st(1)] });
    const s2 = vol({ id: 's2', name: '깨끗한 학교', what: '환경지킴이', from: '2026-04-01', students: [st(1)] });
    expect(dupPairs([s1, s2], empty({ acts: [o] }), roster)).toHaveLength(2);
  });

  it('손으로 넣었다고 표시한 담당 활동과 합쳐도 나이스와 다른 시간이 보인다', () => {
    const v1 = run(bookOf([one(1, '헌혈', 4)]).rows, [], empty()).cv;
    const S = vol({ id: 's1', name: '사랑의 헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 3, students: [st(1)] });
    const hand = { ...v1, put: { ...v1.put, s1: { '10401': { at: NOW, v: S.name, n: '한가온', sig: sigOf(S, S.students[0]) } } } };
    const cv = mergeDup(hand, dupPairs([S], hand, roster)[0], '담일', NOW);
    expect(classView(S, '1-4', roster, cv.put).changed[0].diff).toEqual([{ label: '시간', old: '4시간', now: '3시간' }]);
  });

  it('담당이 똑같은 활동을 올려도 이미 엑셀로 확인한 우리 반 기록의 표시를 빼앗지 않는다', () => {
    const b = bookOf([one(1, '헌혈', 4)]);
    const v1 = run(b.rows, [], empty()).cv;
    const S = vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, students: [st(1)] });
    const again = run(b.rows, [S], v1).cv;
    expect(again).toEqual(v1);
    expect(planNeis(b.rows, [S].concat(v1.acts), v1, {}, SPANS).gone).toEqual([]);
    expect(dupPairs([S], again, roster)).toHaveLength(1);
  });

  it("한 기록과는 '다른 봉사', 다른 기록과는 '같은 봉사'로 고르면 그 둘을 다시 묻지 않는다", () => {
    const A = day({ id: 'a', name: '교실 청소', what: '교실 청소' });
    const S = vol({ id: 's1', name: '사랑의 헌혈', what: '헌혈 참여', from: '2026-09-08', to: '2026-09-08', hours: 3, students: [st(1)] });
    const b = bookOf([one(1, '급식 지도', 4)]);
    const start = empty({ acts: [A] });
    const k1 = planNeis(b.rows, [S, A], start).asks[0];
    expect(k1.vol.id).toBe('a');
    const k2 = planNeis(b.rows, [S, A], start, { [k1.key]: 'new' }).asks.filter((x) => x.key !== k1.key)[0];
    const { cv } = run(b.rows, [S], start, { [k1.key]: 'new', [k2.key]: 'same' });
    expect(dupPairs([S], cv, roster)).toEqual([]);
  });
});

describe('3회차 점검에서 고친 것', () => {
  const st = (n1: number): IVol['students'][0] => ({ id: `1040${n1}`, name: NAMES[n1 - 1] });
  const line = (who: number, name: string, from: string, to: string, what: string, h: number, place: string = SCHOOL): NeisSample => [who, name, from, to, '', what, place, h];

  it('한 물음에 답해도 다른 학생의 정하지 않은 물음은 그대로 남는다', () => {
    const S = vol({ id: 's1', name: '교내 환경 정화', what: '교내 환경 정화', from: '2026-09-08', to: '2026-09-09', hours: 6, students: [st(1), st(2)] });
    const b = bookOf([line(1, '한가온', '2026.09.08.', '', '교내 환경 정화', 3), line(2, '한나래', '2026.09.08.', '', '교내 환경 정화', 3), line(0, '', '2026.09.08.', '2026.09.09.', '환경 정화 봉사', 6)]);
    const first = planNeis(b.rows, [S], empty());
    expect(first.asks.map((a) => a.list.map((x) => x.s.id))).toEqual([['10401'], ['10402']]);
    const next = planNeis(b.rows, [S], empty(), { [first.asks[0].key]: 'same' });
    expect(next.left).toBe(1);
    const { cv } = run(b.rows, [S], empty(), 'same');
    expect(sum('10402', [S], cv)).toBe(9);
  });

  it('담당이 이름만 적어 둔 활동을 나이스와 똑같이 채워 확정하면 고치라고 하지 않는다(개인 봉사 포함)', () => {
    const S = vol({ id: 's1', name: '사랑의 헌혈', from: '', to: '', hours: undefined, what: '', fixedAt: undefined, students: [st(1)] });
    const { cv } = run(bookOf([line(1, '한가온', '2026.09.08.', '', '사랑의 헌혈 참여', 4, '(개인)새솔적십자')]).rows, [S], empty(), 'same');
    const done = { ...S, kind: '개인' as const, from: '2026-09-08', to: '2026-09-08', hours: 4, place: '(개인)새솔적십자', what: '사랑의 헌혈 참여', fixedAt: NOW };
    expect(classView(done, '1-4', roster, cv.put).state).toBe('done');
  });

  it('둘 다 엑셀로 표시된 것을 합치면 나중 엑셀의 시간을 따른다', () => {
    const S = vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, students: [st(1)] });
    const O = vol({ id: 'o1', own: '1-4', name: '적십자', what: '적십자 봉사', from: '2026-09-08', to: '2026-09-08', hours: 3, students: [st(1)] });
    const m = (v: IVol, at: string, x: string): IClassVol['put'][string] => ({ '10401': { at, v: v.name, n: '한가온', sig: sigOf(v, v.students[0]), x } });
    const cv = empty({ acts: [O], put: { s1: m(S, '2026-10-01T00:00:00.000Z', 'x1'), o1: m(O, NOW, 'x2') } });
    const out = mergeDup(cv, dupPairs([S], cv, roster)[0], '담일', NOW);
    expect(classView(S, '1-4', roster, out.put).changed[0].diff).toEqual([{ label: '시간', old: '3시간', now: '4시간' }]);
  });

  it('엑셀의 서로 다른 두 줄이 날짜 없는 담당 활동과 우리 반 활동에 맞춰지면, 담당이 확정해도 겹침으로 묻지 않는다', () => {
    const S = vol({ id: 's1', name: '교실 청소', from: '', to: '', hours: undefined, what: '', fixedAt: undefined, students: [st(1)] });
    const O = vol({ id: 'o1', own: '1-4', name: '교실 청소 당번', what: '교실 청소 당번', from: '2026-09-01', to: '2026-09-30', hours: 5, students: [st(1)] });
    const b = bookOf([line(1, '한가온', '2026.09.01.', '2026.09.30.', '교실 청소 당번', 5), line(0, '', '2026.09.08.', '', '교실 청소', 2)]);
    const { cv } = run(b.rows, [S], empty({ acts: [O] }), 'same');
    const done = { ...S, from: '2026-09-08', to: '2026-09-08', hours: 2, what: '교실 청소', fixedAt: NOW };
    expect(dupPairs([done], cv, roster)).toEqual([]);
    expect(run(b.rows, [S], cv).cv).toEqual(cv);
  });

  it("학교/개인 구분이 다른데 '같은 봉사'면: 우리 반 활동은 나이스대로 바꾸고, 담당 활동은 다르다고 알린다", () => {
    const O = vol({ id: 'o1', own: '1-4', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, students: [st(1)] });
    const b = bookOf([line(1, '한가온', '2026.09.08.', '', '헌혈', 4, '(개인)새솔적십자')]);
    const mine = run(b.rows, [], empty({ acts: [O] }), 'same').cv;
    expect(mine.acts).toMatchObject([{ id: 'o1', kind: '개인', place: '(개인)새솔적십자' }]);
    const two = run(b.rows, [], empty({ acts: [{ ...O, students: [st(1), st(2)] }] }), 'same').cv;
    expect(two.acts.map((a) => [a.kind, a.students.map((s) => s.id)])).toEqual([['학교', ['10402']], ['개인', ['10401']]]);
    const S = { ...O, own: undefined, id: 's1' };
    expect(classView(S, '1-4', roster, run(b.rows, [S], empty(), 'same').cv.put).changed[0].diff.map((d) => d.label)).toEqual(['학교/개인 구분']);
  });
});

describe('4회차 점검에서 고친 것', () => {
  const st = (n1: number): IVol['students'][0] => ({ id: `1040${n1}`, name: NAMES[n1 - 1] });
  const line = (who: number, name: string, h: number = 4, place: string = SCHOOL, what: string = '헌혈'): NeisSample => [who, name, '2026.09.08.', '', '', what, place, h];
  const again = (cv: IClassVol, lines: NeisSample[], list: typeof roster): { cv: IClassVol; gone: number } => {
    const b = neisBook(parseNeisVol(neisSheet(lines))!, '1-4', 2026, list);
    const base = renumber(cv, b.rows, list);
    const ids: { [k: string]: string } = {};
    b.rows.forEach((r) => (ids[r.key] = `r${++n}`));
    const plan = planNeis(b.rows, base.acts, base, {}, b.spans, list);
    return { cv: applyNeis(cv, { school: [], rows: b.rows, spans: b.spans, roster: list, picks: {}, skip: {}, ids, cls: '1-4', by, now: NOW }).cv, gone: plan.gone.length };
  };

  it('번호가 바뀐 학생은 새 번호로 옮긴다(서로 바뀐 것도). 두 번 들어가지 않고 지우라고 하지 않는다', () => {
    const first = run(bookOf([line(1, '한가온'), line(5, '한마루'), line(6, '한바다')]).rows, [], empty()).cv;
    // 한마루가 나가고 한바다가 5번이 됨
    const left = roster.filter((r) => r.name !== '한마루').map((r) => (r.name === '한바다' ? { ...r, id: '10405' } : r));
    const a = again(run(bookOf([line(1, '한가온'), line(6, '한바다')]).rows, [], empty()).cv, [line(1, '한가온'), line(5, '한바다')], left);
    expect(a.gone).toBe(0);
    expect(a.cv.acts.map((x) => x.students.map((s) => s.id))).toEqual([['10401', '10405']]);
    expect(classView(a.cv.acts[0], '1-4', left, a.cv.put)).toMatchObject({ state: 'done', removed: [], gone: [] });
    // 5번과 6번이 서로 바뀜
    const swap = roster.map((r) => (r.name === '한바다' ? { ...r, id: '10405' } : r.name === '한마루' ? { ...r, id: '10406' } : r));
    const b = again(first, [line(1, '한가온'), line(5, '한바다'), line(6, '한마루')], swap);
    expect(b.cv.acts).toHaveLength(1);
    expect(b.cv.acts[0].students.map((s) => [s.id, s.name])).toEqual([['10401', '한가온'], ['10405', '한바다'], ['10406', '한마루']]);
    expect(classView(b.cv.acts[0], '1-4', swap, b.cv.put)).toMatchObject({ state: 'done', removed: [] });
  });

  it('이름이 같은 다른 학생의 기록이나 옮길 번호에 남아 있는 학생은 건드리지 않는다', () => {
    const two = roster.concat([{ id: '10407', name: '한나래' }]);
    const cv = run(bookOf([line(2, '한나래')]).rows, [], empty()).cv;
    const rows = neisBook(parseNeisVol(neisSheet([line(7, '한나래')]))!, '1-4', 2026, two).rows;
    expect(renumber(cv, rows, two)).toBe(cv);
  });

  it("전출해 명단에서 빠진 학생은 '이번 엑셀에 없는 봉사'로 세지 않는다", () => {
    const cv = run(bookOf([line(1, '한가온'), line(2, '한나래')]).rows, [], empty()).cv;
    const left = roster.filter((r) => r.name !== '한나래');
    const b = neisBook(parseNeisVol(neisSheet([line(1, '한가온'), line(2, '한나래')]))!, '1-4', 2026, left);
    expect(b.away).toHaveLength(1);
    expect(planNeis(b.rows, cv.acts, cv, {}, b.spans, left).gone).toEqual([]);
    expect(planNeis(b.rows, cv.acts, cv, {}, b.spans).gone).toHaveLength(1);
  });

  it('같은 날 두 번 받아 함께 압축한 엑셀은 나중에 받은 것을 쓴다', async () => {
    const xl = async (h: number): Promise<ArrayBuffer> => {
      const wb = new (await loadExcelJS()).Workbook();
      const ws = wb.addWorksheet('sheet1');
      neisSheet([line(1, '한가온', h)]).forEach((r, i) => r.forEach((c, k) => c && (ws.getCell(i + 1, k + 1).value = /^\d+$/.test(c) ? Number(c) : c)));
      return (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
    };
    const zip = new (await loadJSZip())();
    zip.file('누가기록 (1).xlsx', await xl(3), { date: new Date('2026-12-27T03:00:00Z') });
    zip.file('누가기록.xlsx', await xl(4), { date: new Date('2026-12-27T01:00:00Z') });
    const b = neisBook(await readNeisVol([{ name: 'a.zip', data: (await zip.generateAsync({ type: 'arraybuffer' })) as ArrayBuffer, at: 1 }]), '1-4', 2026, roster);
    expect(b.rows.map((r) => r.h)).toEqual([3]);
    expect(b.old).toEqual(['누가기록.xlsx']);
  });

  it("담당이 확정하기 전에 '같은 봉사'로 정했어도, 확정한 학교/개인 구분이 나이스와 다르면 알린다", () => {
    const S = vol({ id: 's1', name: '책 나눔', what: '', from: '', to: '', hours: undefined, fixedAt: undefined, students: [st(1)] });
    const { cv } = run(bookOf([line(1, '한가온', 4, '(개인)새솔도서관', '책 나눔')]).rows, [S], empty(), 'same');
    const done = { ...S, what: '책 나눔', from: '2026-09-08', to: '2026-09-08', hours: 4, fixedAt: NOW, place: '(학교)새솔도서관' };
    expect(classView(done, '1-4', roster, cv.put).changed[0].diff.map((d) => d.label)).toEqual(['학교/개인 구분']);
  });

  it('활동 이름에 학생 이름이 들어 있다고 비슷한 봉사로 묻지 않는다', () => {
    const O = vol({ id: 'o1', own: '1-4', name: '한가온 개인 봉사', what: '도서관 책 정리', from: '2026-09-01', to: '2026-09-30', hours: 2, students: [st(1)] });
    expect(planNeis(bookOf([line(1, '한가온')]).rows, [O], empty({ acts: [O] })).asks).toEqual([]);
  });

  it('학교 활동이 많아도 오래 걸리지 않는다', () => {
    const many = Array.from({ length: 150 }, (_x, j) => vol({ id: `s${j}`, name: `교내 환경 정화 활동 ${j}`, what: `환경 정화 ${j}`, from: `2026-0${3 + (j % 6)}-15`, to: '', hours: 2, students: roster.concat(Array.from({ length: 230 }, (_y, q) => ({ id: `2${String(100 + (q % 9)).slice(1)}${String(101 + (q % 30)).slice(1)}`, name: '두둘' }))) }));
    const rows = bookOf(Array.from({ length: 60 }, (_x, k) => line((k % 6) + 1, NAMES[k % 6], 1 + (k % 4), SCHOOL, `교내 환경 정화 ${k}`))).rows;
    const t = Date.now();
    planNeis(rows, many, empty(), {}, SPANS, roster);
    expect(Date.now() - t).toBeLessThan(3000);
  });
});

describe('5회차 점검에서 고친 것', () => {
  const line = (who: number, name: string, h: number = 4, place: string = SCHOOL): NeisSample => [who, name, '2026.09.08.', '', '', '헌혈', place, h];
  const moved = roster.filter((r) => r.name !== '한마루').map((r) => (r.name === '한바다' ? { ...r, id: '10405' } : r));
  const put = (cv: IClassVol, lines: NeisSample[], list: typeof roster, school: IVol[] = []): IClassVol => {
    const b = neisBook(parseNeisVol(neisSheet(lines))!, '1-4', 2026, list);
    const ids: { [k: string]: string } = {};
    b.rows.forEach((r) => (ids[r.key] = `q${++n}`));
    return applyNeis(cv, { school, rows: b.rows, spans: b.spans, roster: list, picks: {}, skip: {}, ids, cls: '1-4', by, now: NOW }).cv;
  };
  const hours = (cv: IClassVol, id: string, school: IVol[] = []): number => sum(id, school, cv);

  it('새 번호 자리에 전출한 학생이 남아 있어도, 나중에 그 학생을 빼고 다시 넣을 때 두 번 들어가지 않는다', () => {
    const lines = [line(1, '한가온'), line(5, '한바다')];
    let cv = put(put(empty(), [line(1, '한가온'), line(5, '한마루'), line(6, '한바다')], roster), lines, moved);
    // 전출한 한마루의 옛 기록은 그대로, 한바다는 새 활동에만
    expect(cv.acts.map((a) => a.students.map((s) => s.id + s.name))).toEqual([['10401한가온', '10405한마루'], ['10405한바다']]);
    cv = { ...cv, acts: cv.acts.map((a) => ({ ...a, students: a.students.filter((s) => s.name !== '한마루') })) };
    const next = put(cv, lines, moved);
    expect(hours(next, '10405')).toBe(4);
    expect(dupPairs([], next, moved)).toEqual([]);
    expect(put(next, lines, moved)).toEqual(next);
  });

  it('활동의 번호를 먼저 바로잡았으면(담임이든 담당이든) 엑셀을 넣을 때 옛 번호 표시가 따라 옮겨져, 지우라고 하지 않는다', () => {
    const lines = [line(1, '한가온'), line(5, '한바다')];
    const own = put(empty(), [line(1, '한가온'), line(6, '한바다')], roster);
    const fixed = { ...own, acts: own.acts.map((a) => ({ ...a, students: [{ id: '10401', name: '한가온' }, { id: '10405', name: '한바다' }] })) };
    const a = put(fixed, lines, moved);
    expect(classView(a.acts[0], '1-4', moved, a.put)).toMatchObject({ state: 'done', removed: [] });
    const S = vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, students: [{ id: '10401', name: '한가온' }, { id: '10406', name: '한바다' }] });
    const S2 = { ...S, students: [{ id: '10401', name: '한가온' }, { id: '10405', name: '한바다' }] };
    const b = put(put(empty(), [line(1, '한가온'), line(6, '한바다')], roster, [S]), lines, moved, [S2]);
    expect(b.acts).toEqual([]);
    expect(classView(S2, '1-4', moved, b.put)).toMatchObject({ state: 'done', removed: [] });
  });

  it('이름이 같은 학생이 전출해도 그 기록을 남은 학생 것으로 바꾸지 않는다', () => {
    const two = roster.concat([{ id: '10407', name: '한나래' }]);
    const S = vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, students: [{ id: '10407', name: '한나래' }] });
    const cv = put(empty(), [line(2, '한나래'), line(7, '한나래')], two, [S]);
    const left = two.filter((r) => r.id !== '10402');
    const next = put(cv, [line(7, '한나래')], left, [S]);
    expect(hours(next, '10407', [S])).toBe(4);
    expect(next.acts.map((a) => a.students.map((s) => s.id))).toEqual([['10402']]);
  });

  it('합칠 때 나이스의 학교/개인 구분이 다르면 알린다', () => {
    const cv = put(empty(), [line(1, '한가온', 4, '(개인)새솔적십자')], roster);
    const S = vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, place: '(학교)새솔적십자', students: [{ id: '10401', name: '한가온' }] });
    const m = mergeDup(cv, dupPairs([S], cv, roster)[0], '담일', NOW);
    expect(classView(S, '1-4', roster, m.put).changed[0].diff.map((d) => d.label)).toEqual(['학교/개인 구분']);
  });
});

describe('6회차 점검에서 고친 것', () => {
  const line = (who: number, name: string, h: number = 4): NeisSample => [who, name, '2026.09.08.', '', '', '헌혈', SCHOOL, h];
  const who = (id: number, name: string): { id: string; name: string } => ({ id: `104${id < 10 ? '0' : ''}${id}`, name });
  const S = (students: { id: string; name: string }[]): IVol => vol({ id: 's1', name: '헌혈', what: '헌혈', from: '2026-09-08', to: '2026-09-08', hours: 4, students });
  const read = (lines: NeisSample[], list: typeof roster): ReturnType<typeof neisBook> => neisBook(parseNeisVol(neisSheet(lines))!, '1-4', 2026, list);
  const put = (cv: IClassVol, lines: NeisSample[], list: typeof roster, school: IVol[] = []): IClassVol => {
    const b = read(lines, list);
    const ids: { [k: string]: string } = {};
    b.rows.forEach((r) => (ids[r.key] = `z${++n}`));
    return applyNeis(cv, { school, rows: b.rows, spans: b.spans, roster: list, picks: {}, skip: {}, ids, cls: '1-4', by, now: NOW }).cv;
  };

  it('담당이 활동에서 뺀 학생은 나이스에 남아 있어도 되살리지 않고, 나이스에서 지우라는 안내를 남긴다', () => {
    const lines = [line(1, '한가온'), line(2, '한나래')];
    const cv = put(empty(), lines, roster, [S([who(1, '한가온'), who(2, '한나래')])]);
    const cut = S([who(1, '한가온')]);
    const b = read(lines, roster);
    const plan = planNeis(b.rows, [cut], cv, {}, b.spans, roster);
    expect(plan.fresh).toEqual([]);
    expect(plan.cut.map((x) => [x.vol.id, x.row.name])).toEqual([['s1', '한나래']]);
    const next = put(cv, lines, roster, [cut]);
    expect(next.acts).toEqual([]);
    expect(classView(cut, '1-4', roster, next.put).removed.map((x) => x.id)).toEqual(['10402']);
    // 담당이 다시 넣으면 그대로 맞는다
    expect(classView(S([who(1, '한가온'), who(2, '한나래')]), '1-4', roster, next.put).state).toBe('done');
    // 손으로 '넣었어요'를 누른 표시여도 같다
    const hand = { ...cv, put: { s1: { '10402': { ...cv.put.s1['10402'], x: undefined } } } };
    expect(planNeis(b.rows, [cut], hand, {}, b.spans, roster).cut).toHaveLength(1);
  });

  it('같은 활동에 이름이 같은 두 학생이 있을 때 한 명이 전출해도 그 기록이 지워지지 않는다', () => {
    const two = roster.concat([who(7, '한나래')]);
    const cv = put(empty(), [line(1, '한가온'), line(2, '한나래'), line(7, '한나래')], two);
    const left = two.filter((r) => r.id !== '10402');
    const next = put(cv, [line(1, '한가온'), line(7, '한나래')], left);
    expect(next.acts.map((a) => a.students.map((s) => s.id))).toEqual([['10401', '10402', '10407']]);
  });

  it('번호가 바뀐 뒤 담당이 나중에 명단을 고쳐도 표시는 하나뿐이고, 없는 봉사라고 하지 않는다', () => {
    const moved = roster.map((r) => (r.name === '한바다' ? who(9, '한바다') : r));
    const lines = [line(5, '한마루'), line(9, '한바다')];
    let cv = put(empty(), [line(5, '한마루'), line(6, '한바다')], roster, [S([who(5, '한마루'), who(6, '한바다')])]);
    cv = put(cv, lines, moved, [S([who(5, '한마루'), who(6, '한바다')])]);
    const now = S([who(5, '한마루'), who(9, '한바다')]);
    const next = put(cv, lines, moved, [now]);
    expect(Object.keys(next.put).filter((v) => !!next.put[v]['10409'])).toHaveLength(1);
    const b = read(lines, moved);
    const plan = planNeis(b.rows, [now].concat(next.acts), next, {}, b.spans, moved);
    expect(plan.gone).toEqual([]);
    const d = dupPairs([now], next, moved);
    expect(d.map((x) => x.both)).toEqual([false]);
    expect(classView(now, '1-4', moved, mergeDup(next, d[0], '담일', NOW).put).state).toBe('done');
  });

  it('담당의 한 활동을 나이스에 두 줄로 나눠 적었으면, 같은 봉사로 고른 뒤 남은 줄을 알려 준다', () => {
    const year = vol({ id: 's1', name: '환경지킴이', what: '학교 환경 보호', from: '2026-03-09', to: '2026-12-18', hours: 20, students: [who(1, '한가온')] });
    const b = read([[1, '한가온', '2026.03.09.', '2026.07.17.', '', '학교 환경 보호', SCHOOL, 10], [0, '', '2026.08.17.', '2026.12.18.', '', '학교 환경 보호', SCHOOL, 10]], roster);
    const ask = planNeis(b.rows, [year], empty(), {}, b.spans, roster);
    expect(ask.split).toEqual([]);
    const plan = planNeis(b.rows, [year], empty(), { [ask.asks[0].key]: 'same' }, b.spans, roster);
    expect(plan.split.map((x) => x.row.from)).toEqual(plan.fresh.map((x) => x.from));
    expect(plan.split).toHaveLength(1);
  });
});

describe('7회차 점검에서 고친 것', () => {
  const who = (id: number): { id: string; name: string } => ({ id: `1040${id}`, name: NAMES[id - 1] });
  const row = (id: number, from: string, to: string, what: string, h: number): NeisSample => [id, NAMES[id - 1], from, to, '', what, SCHOOL, h];
  const book = (lines: NeisSample[]): ReturnType<typeof neisBook> => neisBook(parseNeisVol(neisSheet(lines))!, '1-4', 2026, roster);
  const plan = (cv: IClassVol, lines: NeisSample[], school: IVol[] = [], picks: { [k: string]: NeisPick } = {}): ReturnType<typeof planNeis> => {
    const b = book(lines);
    return planNeis(b.rows, school.concat(cv.acts), cv, picks, b.spans, roster);
  };
  const put = (cv: IClassVol, lines: NeisSample[], school: IVol[] = [], picks: { [k: string]: NeisPick } = {}): IClassVol => {
    const b = book(lines);
    const ids: { [k: string]: string } = {};
    b.rows.forEach((r) => (ids[r.key] = `y${++n}`));
    return applyNeis(cv, { school, rows: b.rows, spans: b.spans, roster, picks, skip: {}, ids, cls: '1-4', by, now: NOW }).cv;
  };
  const hand = (v: IVol, ids: number[]): IClassVol['put'] => ({ [v.id]: ids.reduce((a: IClassVol['put'][string], i) => ({ ...a, [who(i).id]: { at: NOW, v: v.name, n: who(i).name, sig: sigOf(v, who(i)) } }), {}) });
  const clean = (o: Partial<IVol> = {}): IVol => vol({ id: 's1', name: '교내 환경정화', what: '교내 환경 정화 활동', from: '2026-04-10', to: '2026-04-10', hours: 4, students: [who(1)], ...o });

  it('1학기 엑셀에서 맞춘 1년 활동에 2학기 줄이 새로 생기면, 나눠 적은 것인지 알려 준다', () => {
    const draft = vol({ id: 's1', name: '급식 질서 지도', what: '급식 질서 지도', from: '2026-03-09', to: '2026-12-18', hours: undefined, fixedAt: undefined, students: [who(1)] });
    const one = row(1, '2026.03.09.', '2026.07.15.', '급식 질서 지도', 10);
    const cv = put(empty(), [one], [draft], { [plan(empty(), [one], [draft]).asks[0].key]: 'same' });
    const p = plan(cv, [one, row(1, '2026.08.17.', '2026.12.18.', '급식 질서 지도', 10)], [{ ...draft, hours: 20, fixedAt: NOW }]);
    expect(p.fresh).toHaveLength(1);
    expect(p.split.map((x) => x.row.from)).toEqual(['2026-08-17']);
  });

  it('같은 날의 전혀 다른 봉사는 나눠 적은 줄이라고 하지 않는다', () => {
    const lines = [row(1, '2026.04.10.', '', '교내 환경 정화', 3), row(1, '2026.04.10.', '', '급식 배식 도우미', 1)];
    const S = clean({ hours: 3 });
    const a = plan(empty(), lines, [S]).asks.filter((x) => x.row.what === '교내 환경 정화')[0];
    const p = plan(empty(), lines, [S], { [a.key]: 'same' });
    expect(p.fresh.map((r) => r.what)).toEqual(['급식 배식 도우미']);
    expect(p.split).toEqual([]);
  });

  it("손으로 '넣었어요'를 누른 뒤 뺀 학생: 같은 날 다른 봉사는 막지 않고, 표시 하나는 한 줄만 막는다", () => {
    const cv = empty({ put: hand(clean(), [1, 2]) });
    const p = plan(cv, [row(2, '2026.04.10.', '', '도서관 책 정리', 4)], [clean()]);
    expect(p.cut).toEqual([]);
    expect(p.fresh).toHaveLength(1);
    const two = plan(cv, [row(2, '2026.04.10.', '', '교내 환경정화', 4), row(2, '2026.04.10.', '', '도서관 책 정리', 4)], [clean()]);
    expect(two.cut.map((x) => x.row.what)).toEqual(['교내 환경정화']);
    expect(two.fresh.map((x) => x.what)).toEqual(['도서관 책 정리']);
  });

  it('손으로 표시한 활동을 지우고 엑셀로 다시 채우면 지우라는 카드가 남지 않는다', () => {
    const cv = put(empty({ put: hand(clean({ id: 'gone' }), [1, 2]) }), [row(1, '2026.04.10.', '', '교내 환경 정화 활동', 4)]);
    expect(Object.keys(cv.put.gone)).toEqual(['10402']);
  });

  it('뺀 학생은 담당 활동과 합친 뒤에도 되살아나지 않는다', () => {
    const lines = [1, 2, 3].map((i) => row(i, '2026.04.10.', '', '교내 환경 정화 활동', 4));
    const cv = put(empty(), lines);
    const less = { ...cv, acts: cv.acts.map((a) => ({ ...a, students: a.students.filter((s) => s.id !== '10403') })) };
    const S = clean({ students: [who(1), who(2)] });
    const m = mergeDup(less, dupPairs([S], less, roster)[0], '담일', NOW);
    expect(m.acts).toEqual([]);
    expect(classView(S, '1-4', roster, m.put).removed.map((x) => x.id)).toEqual(['10403']);
    expect(plan(m, lines, [S]).cut.map((x) => x.row.id)).toEqual(['10403']);
  });

  it("뺀 줄에 '다른 봉사'라고 고른 것은 저장되어 다시 묻지 않는다", () => {
    const lines = [row(2, '2026.04.10.', '', '교내 환경정화', 4)];
    const S = clean({ students: [who(1), who(2)] });
    const cv = put(empty(), lines, [{ ...S, what: '교내 환경정화' }]);
    const B = vol({ id: 's2', name: '책 정리', what: '도서관 책 정리', from: '2026-04-10', to: '2026-04-10', hours: 4, students: [who(2)] });
    const now = [clean({ what: '교내 환경정화' }), B];
    const a = plan(cv, lines, now).asks;
    expect(a.map((x) => x.vol.id)).toEqual(['s2']);
    const next = put(cv, lines, now, { [a[0].key]: 'new' });
    const p = plan(next, lines, now);
    expect(p.asks).toEqual([]);
    expect(p.cut).toHaveLength(1);
  });

  // 8회차
  it("손으로 표시한 뒤 담당이 지우고 다시 올렸으면, '같은 봉사'로 맞출 때 옛 활동의 표시가 남지 않는다(나이스 글이 달라도)", () => {
    const lines = [row(1, '2026.04.10.', '', '학교 주변 쓰레기 줍기', 4), row(2, '2026.04.10.', '', '학교 주변 쓰레기 줍기', 4)];
    const old = clean({ id: 'old', name: '환경의 날 캠페인', what: '환경의 날 캠페인', students: [who(1), who(2)] });
    const S = { ...old, id: 's9' };
    const cv = empty({ put: hand(old, [1, 2]) });
    const next = put(cv, lines, [S], { [plan(cv, lines, [S]).asks[0].key]: 'same' });
    expect(Object.keys(next.put)).toEqual(['s9']);
  });

  it('손으로 표시한 뒤 담당이 다른 활동으로 옮기거나 번호를 바로잡은 학생에게 지우라고 하지 않는다', () => {
    const A = clean();
    const B = clean({ id: 's2', name: '환경 정화 2조', students: [who(2)] });
    const cv = empty({ put: hand(clean({ students: [who(1), who(2)] }), [1, 2]) });
    const next = put(cv, [1, 2].map((i) => row(i, '2026.04.10.', '', '교내 환경 정화 활동', 4)), [A, B]);
    expect(classView(A, '1-4', roster, next.put).removed).toEqual([]);
    expect(classView(B, '1-4', roster, next.put).state).toBe('done');
    // 6번 한바다가 9번이 됨
    const list = roster.map((r) => (r.name === '한바다' ? { ...r, id: '10409' } : r));
    const C = clean({ students: [{ id: '10409', name: '한바다' }] });
    const b = neisBook(parseNeisVol(neisSheet([[9, '한바다', '2026.04.10.', '', '', '교내 환경 정화 활동', SCHOOL, 4]]))!, '1-4', 2026, list);
    const out = applyNeis(empty({ put: hand(clean({ students: [who(6)] }), [6]) }), { school: [C], rows: b.rows, spans: b.spans, roster: list, picks: {}, skip: {}, ids: {}, cls: '1-4', by, now: NOW }).cv;
    expect(classView(C, '1-4', list, out.put)).toMatchObject({ state: 'done', removed: [] });
  });

  it('뺀 학생의 줄이 나이스에 따로 남아 있으면 다른 줄이 맞춰져도 지우라는 안내가 남는다', () => {
    const cv = empty({ put: hand(clean({ students: [who(1), who(2)] }), [1, 2]) });
    const B = clean({ id: 's2', name: '교외 환경 정화 활동', what: '교외 환경 정화 활동', students: [who(2)] });
    const lines = [row(1, '2026.04.10.', '', '교내 환경 정화 활동', 4), row(2, '2026.04.10.', '', '교외 환경 정화 활동', 4), row(0, '2026.04.10.', '', '교내 환경 정화 활동', 4)];
    lines[2][1] = '';
    const p = plan(cv, lines, [clean(), B]);
    expect(p.cut.map((x) => x.row.what)).toEqual(['교내 환경 정화 활동']);
    const next = put(cv, lines, [clean(), B]);
    expect(classView(clean(), '1-4', roster, next.put).removed.map((x) => x.id)).toEqual(['10402']);
    // 담당 활동 B가 아직 없어도, 비슷한 두 줄 가운데 뺀 봉사와 글이 같은 줄을 막는다
    const q = plan(cv, lines, [clean()]);
    expect(q.cut.map((x) => x.row.what)).toEqual(['교내 환경 정화 활동']);
    expect(q.fresh.map((x) => x.what)).toEqual(['교외 환경 정화 활동']);
  });

  it('남은 학생이 모두 옮겨 가 활동이 없어져도 뺀 학생은 되살아나지 않는다', () => {
    const lines = [1, 2, 3].map((i) => row(i, '2026.04.10.', '', '교내 환경정화', 4));
    const cv = put(empty(), lines);
    const less = { ...cv, acts: cv.acts.map((a) => ({ ...a, students: a.students.filter((s) => s.id !== '10402') })) };
    const moved = [row(1, '2026.04.17.', '', '교내 환경정화', 4), row(2, '2026.04.10.', '', '교내 환경정화', 4), row(3, '2026.04.17.', '', '교내 환경정화', 4)];
    const picks = plan(less, moved).asks.reduce((a: { [k: string]: NeisPick }, x) => ({ ...a, [x.key]: 'same' as NeisPick }), {});
    const next = put(less, moved, [], picks);
    const p = plan(next, moved);
    expect([p.cut.length, p.fresh.length, p.asks.length]).toEqual([1, 0, 0]);
    expect(put(next, moved)).toEqual(next);
  });

  it('손으로 표시한 뒤 뺀 학생의 나이스 글이 많이 다르면 알려 준다', () => {
    const v = clean({ name: '환경의 날 캠페인', what: '환경의 날 캠페인' });
    const p = plan(empty({ put: hand(v, [1, 2]) }), [row(2, '2026.04.10.', '', '교내외 쓰레기 줍기', 4)], [v]);
    expect(p.fresh).toHaveLength(1);
    expect(p.perhaps.map((x) => x.vol.name)).toEqual(['환경의 날 캠페인']);
  });

  it('합칠 때 남길 활동에 그 학생이 있으면, 글씨만 다른 것을 고치라고 하지 않는다', () => {
    const cv = put(empty(), [1, 2, 3].map((i) => row(i, '2026.04.10.', '', '교내 환경정화', 4)));
    const less = { ...cv, acts: cv.acts.map((a) => ({ ...a, students: a.students.filter((s) => s.id !== '10402') })) };
    const S = clean({ students: [who(1), who(2), who(3)] });
    const m = mergeDup(less, dupPairs([S], less, roster)[0], '담일', NOW);
    expect(classView(S, '1-4', roster, m.put)).toMatchObject({ state: 'done', changed: [] });
  });

  it('우리 반 활동을 나이스에 학기별 두 줄로 적었으면, 같은 봉사로 고르고 둘 다 넣어야 합계가 맞으니 체크를 끄라고 하지 않는다', () => {
    const O = vol({ id: 'o1', own: '1-4', name: '급식 도우미', what: '급식 도우미', from: '2026-03-02', to: '2026-12-18', hours: 20, students: [who(1)] });
    const lines = [row(1, '2026.03.02.', '2026.07.17.', '급식 도우미', 10), row(1, '2026.08.17.', '2026.12.18.', '급식 도우미', 10)];
    const cv = empty({ acts: [O] });
    const picks = { [plan(cv, lines).asks[0].key]: 'same' as NeisPick };
    expect(plan(cv, lines, [], picks).split).toEqual([]);
    expect(sum('10401', [], put(cv, lines, [], picks))).toBe(20);
  });
});
