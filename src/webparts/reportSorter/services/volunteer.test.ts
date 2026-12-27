import * as util from 'util';
import JSZip from 'jszip';
import { IStudent } from './classify';
import {
  IVol,
  addStudents,
  blankVol,
  classStatus,
  classView,
  clsSig,
  hoursText,
  markPut,
  missingOf,
  neisDate,
  newVolId,
  okMap,
  orphanPuts,
  pasteStudents,
  pickMode,
  readHours,
  readIdLine,
  readPaste,
  saveBlock,
  sigDiff,
  sigOf,
  spanText,
  spreadHours,
  studentDiff,
  tidyHours,
  toTell,
  toldAfter,
  unmarkPut,
  validVol,
  volChatHtml,
  volsOfClass,
  warnsOf
} from './volunteer';
import { VolChangedError, canEditVol, classBookRows, upsertVol } from './volunteerStore';
import { IRegAct, IRegStudent, classRows, fillRegister, planRegPages, regPlace, regWhen, registerStudents } from './volunteerRegister';
import { ICertPage, certStudents, hwpxRows, interpretCert, matchPeople, matchPerson, mergeCert, placeText, readCat, readCertFile, readWhen, setCertReaders, undecided } from './volunteerCert';
import { cellRows, findCells, peopleRowCount } from './certGrid';

const G = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!G.TextEncoder) G.TextEncoder = util.TextEncoder;
if (!G.TextDecoder) G.TextDecoder = util.TextDecoder;

// 이름은 모두 지어낸 것
const NAMES = ['강이루', '고아람', '남다솜', '노을찬', '도하늘', '마루온', '차은호', '문가람', '민새솔', '박한결'];
const roster: IStudent[] = NAMES.map((name, i) => ({ grade: 1, cls: 4, num: i + 1, name })).concat([
  { grade: 1, cls: 1, num: 5, name: '고은결' },
  { grade: 1, cls: 10, num: 17, name: '도예준' },
  { grade: 2, cls: 4, num: 8, name: '문가람' },
  { grade: 2, cls: 7, num: 22, name: '탁한별' }
]);
const cls14 = NAMES.map((name, i) => ({ id: `104${String(i + 1).padStart(2, '0')}`, name }));
const vol = (o: Partial<IVol> = {}): IVol => ({
  ...blankVol({ name: '서나래', email: 'snr@x' }),
  id: 'v1',
  name: '환경지킴이',
  at: '2026-03-02T00:00:00Z',
  from: '2026-03-09',
  to: '2026-12-18',
  hours: 10,
  what: '학교 환경 보호 캠페인 활동',
  students: [cls14[6], { id: '10117', name: '바깥' }],
  ...o
});

describe('봉사활동: 빈칸과 저장', () => {
  it('이름과 학생만 있으면 저장되고, 나머지는 빈칸 목록에 나온다', () => {
    const v = { ...blankVol({ name: 'a', email: '' }), id: 'v', name: '환경지킴이', students: [cls14[0]] };
    expect(saveBlock(v)).toBeUndefined();
    expect(missingOf(v)).toEqual(['시작일자', '시간', '봉사활동내용']);
    expect(missingOf(vol())).toEqual([]);
  });
  it('이름·학생이 없거나 날짜·시간이 틀리면 저장하지 않는다', () => {
    expect(saveBlock(vol({ name: ' ' }))).toMatch('활동 이름');
    expect(saveBlock(vol({ name: '???' }))).toMatch('쓸 수 있는 글자');
    expect(saveBlock(vol({ students: [] }))).toBe('학생을 한 명 이상 골라 주세요.');
    expect(saveBlock(vol({ from: '2026-12-01', to: '2026-03-01' }))).toMatch('종료일자');
    expect(saveBlock(vol({ from: '', to: '2026-03-01' }))).toMatch('시작일자');
    expect(saveBlock(vol({ hours: NaN }))).toMatch('숫자');
    expect(saveBlock(vol({ students: [{ ...cls14[0], h: 1.5 }] }))).toMatch('숫자');
  });
  it('일부 학생의 시간만 비면 몇 명인지 알린다', () => {
    expect(missingOf(vol({ hours: undefined, students: [{ ...cls14[0], h: 5 }, cls14[1]] }))).toEqual(['시간(1명)']);
  });
  it('종료일자가 비면 하루 활동이고, 8시간을 넘으면 알린다', () => {
    expect(missingOf(vol({ to: '' }))).toEqual([]);
    expect(warnsOf(vol({ to: '' }), 2026)[0]).toMatch('8시간');
    expect(warnsOf(vol({ to: '', hours: 8 }), 2026)).toEqual([]);
    expect(warnsOf(vol({ from: '2026-02-20', to: '2026-03-02' }), 2026)[0]).toMatch('2026학년도');
    expect(warnsOf(vol({ from: '2027-02-28', to: '2027-02-28', hours: 4 }), 2026)).toEqual([]);
  });
  it('글자', () => {
    expect(neisDate('2026-03-09')).toBe('2026.03.09.');
    expect(spanText({ from: '2026-09-01', to: '2027-01-08' }, 2026)).toBe('9. 1. ~ 2027. 1. 8.');
    expect(spanText({ from: '2026-11-20', to: '2026-11-20' }, 2026)).toBe('11. 20. 하루');
    expect(spanText({ from: '', to: '' })).toBe('기간 아직 모름');
    expect(readHours('10시간')).toBe(10);
    expect(readHours('')).toBeUndefined();
    expect(readHours('3.5')).toBeNaN();
    expect(readHours('0')).toBeNaN();
    expect(hoursText(vol({ hours: 4, students: [...cls14.slice(0, 5), { ...cls14[6], h: 2 }] }))).toBe('4시간 · 2시간');
  });
  it('모두 같은 시간이면 활동 시간으로 올린다', () => {
    const t = tidyHours(vol({ hours: undefined, students: cls14.slice(0, 3).map((s) => ({ ...s, h: 6 })) }));
    expect(t.hours).toBe(6);
    expect(t.students[0]).toEqual(cls14[0]);
  });
  it('id는 저마다 다르고 깨진 줄은 거른다', () => {
    expect(newVolId(new Date(1), 0.1)).not.toBe(newVolId(new Date(1), 0.9));
    expect(validVol({ id: 'a', name: 'b', students: [{ id: '104', name: 'x' }] })).toBe(false);
    expect(validVol(undefined)).toBe(false);
    expect(validVol(vol())).toBe(true);
  });
});

describe('봉사활동: 우리 반에서 나이스에 넣기', () => {
  const at = '2026-12-24T01:00:00Z';
  it('확정 전에는 할 일이 없다', () => {
    expect(classView(vol(), '1-4', cls14, {}).state).toBe('doing');
  });
  it('시간이 다르면 묶음이 나뉘고, 우리 반 학생만 나온다', () => {
    const v = vol({ fixedAt: at, students: [cls14[6], { ...cls14[3], h: 5 }, { id: '10117', name: '바깥' }] });
    const c = classView(v, '1-4', cls14, {});
    expect(c.state).toBe('todo');
    expect(c.groups.map((g) => [g.h, g.students.map((s) => s.name).join()])).toEqual([[10, '차은호'], [5, '노을찬']]);
  });
  it('반 전체 / 몇 명만 빼고 / 명단', () => {
    expect(pickMode(cls14, cls14).mode).toBe('all');
    expect(pickMode(cls14.slice(1), cls14)).toEqual({ mode: 'except', out: [cls14[0]] });
    expect(pickMode(cls14.slice(4), cls14).mode).toBe('list');
    expect(pickMode([cls14[0]], [cls14[0]]).mode).toBe('list');
  });
  it('넣은 뒤 바뀌면 바뀐 칸을, 빠지면 지울 학생을 알려 준다', () => {
    const v = vol({ fixedAt: at, students: [cls14[0], cls14[1], cls14[2]] });
    let put = markPut({}, v, v.students, at);
    expect(classView(v, '1-4', cls14, put).state).toBe('done');
    const v2 = { ...v, hours: 6, students: [cls14[0], { ...cls14[1], h: 10 }] };
    const c = classView(v2, '1-4', cls14, put);
    expect(c.changed).toEqual([{ s: cls14[0], diff: [{ label: '시간', old: '10시간', now: '6시간' }] }]);
    expect(c.removed.map((r) => r.mark.n)).toEqual(['남다솜']);
    expect(c.put).toBe(1);
    put = markPut(unmarkPut(put, 'v1', ['10403']), v2, [cls14[0]], at);
    expect(classView(v2, '1-4', cls14, put).state).toBe('done');
    expect(unmarkPut(put, 'v1')).toEqual({});
  });
  it('활동 이름만 바뀌면 나이스에 넣은 것은 그대로다', () => {
    const v = vol({ fixedAt: at });
    expect(sigDiff(sigOf(v, v.students[0]), sigOf({ ...v, name: '새 이름' }, v.students[0]))).toEqual([]);
  });
  it('전출한 학생은 따로 두고, 그 학생 때문에 할 일로 남지 않는다', () => {
    const v = vol({ fixedAt: at, students: [cls14[0], { id: '10430', name: '떠난이' }] });
    const c = classView(v, '1-4', cls14, markPut({}, v, [cls14[0]], at));
    expect(c.gone.map((s) => s.name)).toEqual(['떠난이']);
    expect(c.state).toBe('done');
  });
  it('지워진 활동은 넣은 기록으로 알려 준다', () => {
    const v = vol({ fixedAt: at, students: [cls14[0]] });
    const put = markPut({}, v, v.students, at);
    expect(orphanPuts(put, [])[0]).toMatchObject({ vol: 'v1', name: '환경지킴이' });
    expect(orphanPuts(put, [v])).toEqual([]);
    expect(volsOfClass([{ ...v, students: [{ id: '20101', name: 'x' }] }], { acts: [], put }, '1-4')).toHaveLength(1);
  });
});

describe('봉사활동: 담임 안내', () => {
  const at = '2026-12-24T01:00:00Z';
  it('확정 전에는 첫 안내만, 확정 뒤에는 확정 안내, 바뀐 반에만 다시', () => {
    let v = vol({ students: [cls14[0], { id: '10105', name: '고은결' }] });
    expect(toTell(v)).toEqual([{ cls: '1-1', kind: 'first' }, { cls: '1-4', kind: 'first' }]);
    v = { ...v, told: { '1-1': toldAfter(v, '1-1', 'first', at), '1-4': toldAfter(v, '1-4', 'first', at) } };
    expect(toTell(v)).toEqual([]);
    v = { ...v, fixedAt: at };
    expect(toTell(v).map((x) => x.kind)).toEqual(['fixed', 'fixed']);
    v = { ...v, told: { '1-1': toldAfter(v, '1-1', 'fixed', at), '1-4': toldAfter(v, '1-4', 'fixed', at) } };
    expect(toTell(v)).toEqual([]);
    const w = { ...v, students: [{ ...cls14[0], h: 3 }, v.students[1]] };
    expect(toTell(w)).toEqual([{ cls: '1-4', kind: 'changed' }]);
    const gone = { ...v, students: [v.students[1]] };
    expect(toTell(gone)).toEqual([{ cls: '1-4', kind: 'changed' }]);
    expect(toTell({ ...gone, told: { ...v.told, '1-4': toldAfter(gone, '1-4', 'changed', at) } })).toEqual([]);
  });
  it('우리 반 활동은 알리지 않는다', () => {
    expect(toTell(vol({ own: '1-4', fixedAt: at }))).toEqual([]);
  });
  it('채팅 글: 태그를 막고, 우리 반 학생만 적는다', () => {
    const v = vol({ name: '<b>x</b>', students: [cls14[6], { ...cls14[3], h: 5 }, { id: '10117', name: '바깥' }] });
    const first = volChatHtml({ vol: { ...v, from: '', to: '', hours: undefined }, cls: '1-4', kind: 'first', who: '서나래', year: 2026 });
    expect(first).toContain('&lt;b&gt;x');
    expect(first).toContain('지금은 나이스에 넣지 않으셔도 됩니다');
    expect(first).not.toContain('바깥');
    const fixed = volChatHtml({ vol: v, cls: '1-4', kind: 'fixed', who: '서나래', year: 2026 });
    expect(fixed).toContain('<b>10시간</b>: 7번 차은호<br><b>5시간</b>: 4번 노을찬');
    expect(fixed).toContain('2026.03.09. ~ 2026.12.18.');
    expect(volChatHtml({ vol: { ...v, students: [] }, cls: '1-4', kind: 'changed', who: 'a', year: 2026 })).toContain('빠졌습니다');
  });
  it('표는 이름이 아니라 나이스에 넣을 내용으로 만든다', () => {
    expect(clsSig(vol(), '1-4')).toBe(clsSig(vol({ name: '다른 이름' }), '1-4'));
    expect(clsSig(vol(), '1-4')).not.toBe(clsSig(vol({ place: '다른 곳' }), '1-4'));
  });
});

describe('봉사활동: 학번 붙여넣기', () => {
  it('여러 모양을 읽는다', () => {
    expect(readIdLine('10105 고은결')).toEqual({ id: '10105', name: '고은결' });
    expect(readIdLine('10115')).toEqual({ id: '10115' });
    expect(readIdLine('1-4-7 차은호')).toEqual({ id: '10407', name: '차은호' });
    expect(readIdLine('1학년 4반 20번')).toEqual({ id: '10420' });
    expect(readIdLine('1학년 10반 17번 도예준 5시간')).toEqual({ id: '11017', name: '도예준', h: 5 });
    expect(readIdLine('10628 김철수 10  ← 끝의 10은 시간')).toEqual({ id: '10628', name: '김철수', h: 10 });
    expect(readIdLine('1\t4\t7\t차은호\t10')).toEqual({ id: '10407', name: '차은호', h: 10 });
    expect(readIdLine('12\t1\t4\t7\t차은호\t10')).toEqual({ id: '10407', name: '차은호', h: 10 });
    expect(readIdLine('1 4 7')).toEqual({ id: '10407' });
    expect(readIdLine('1407 차은호')).toEqual({ id: '10407', name: '차은호' });
    expect(readIdLine('차은호 10407')).toEqual({ id: '10407', name: '차은호' });
    expect(readIdLine('예) 10105 홍길동')).toEqual({ id: '10105', name: '홍길동' });
    expect(readIdLine('차 은호 10407')).toEqual({ id: '10407', name: '차은호' });
    expect(readIdLine('２０１０５')).toEqual({ id: '20105' });
    expect(readIdLine('- 10105')).toEqual({ id: '10105' });
  });
  it('시간이 아닌 숫자를 시간으로 읽지 않는다', () => {
    expect(readIdLine('2026')).toEqual({});
    expect(readIdLine('10407').h).toBeUndefined();
  });
  it('명단과 맞춰 결과를 나눈다', () => {
    const rows = readPaste('학년\t반\t번호\t이름\n10105 고은결\n10407\n11017 도예진\n10452\n10105\n문가람\n탁한별 3\n\n', roster);
    expect(rows.map((r) => r.kind)).toEqual(['ok', 'ok', 'name', 'none', 'dup', 'many', 'ok']);
    expect(rows[2].typed).toBe('도예진');
    expect(pasteStudents(rows, {}).map((s) => s.id)).toEqual(['10105', '10407', '20722']);
    expect(pasteStudents(rows, { 2: '11017', 5: '20408' }).map((s) => s.id)).toEqual(['10105', '10407', '11017', '20408', '20722']);
    expect(pasteStudents(rows, {})[2].h).toBe(3);
  });
  it("맨 앞 '연번' 칸은 빼고 읽는다(R5F-2)", () => {
    const rows = readPaste('연번\t학년\t반\t번호\r\n1\t1\t4\t2\r\n2\t1\t4\t3\r\n', roster);
    expect(rows.map((r) => [r.kind, r.student && r.student.name, r.h])).toEqual([['ok', '고아람', undefined], ['ok', '남다솜', undefined]]);
  });
  it('이름이 앞에 있는 표의 번호를 봉사 시간으로 읽지 않는다(R6E-1)', () => {
    const read = (t: string): unknown[] => readPaste(t, roster).map((r) => [r.kind, r.student && r.student.name, r.h]);
    expect(read('성명\t학년\t반\t번호\n강이루\t1\t4\t1\n고아람\t1\t4\t2')).toEqual([['ok', '강이루', undefined], ['ok', '고아람', undefined]]);
    expect(readIdLine('강이루 1 4 1')).toEqual({ id: '10401', name: '강이루' });
    expect(read('이름\t번호\n강이루\t1\n고아람\t2')).toEqual([['ok', '강이루', undefined], ['ok', '고아람', undefined]]);
    expect(read('연번 이름 번호\n1 강이루 1\n2 고아람 2')).toEqual([['ok', '강이루', undefined], ['ok', '고아람', undefined]]);
    // 시간 칸이 따로 있으면 그 칸을 읽고, 비었으면 번호를 시간으로 읽지 않는다
    expect(read('이름\t학년\t반\t번호\t시간\n강이루\t1\t4\t1\t3\n고아람\t1\t4\t2\t')).toEqual([['ok', '강이루', 3], ['ok', '고아람', undefined]]);
    expect(read('이름\t번호\t봉사 시간\n강이루\t1\t3\n고아람\t2\t')).toEqual([['ok', '강이루', 3], ['ok', '고아람', undefined]]);
    // 제목이 없으면 예전처럼 끝 숫자는 시간
    expect(read('강이루 3')).toEqual([['ok', '강이루', 3]]);
  });
  describe('붙여 넣은 표의 열 순서를 모두 본다(R7B-6)', () => {
    const cells: { [k: string]: (i: number) => string[] } = {
      이름: (i) => [cls14[i].name],
      학번: (i) => [cls14[i].id],
      학년반번호: (i) => ['1', '4', String(+cls14[i].id.slice(3))],
      번호: (i) => [String(+cls14[i].id.slice(3))],
      시간: (i) => [i ? '' : '4'],
      비고: () => ['안내함'],
      연번: (i) => [String(i + 1)]
    };
    let hourTitle = '시간';
    const head = (k: string): string[] => (k === '학년반번호' ? ['학년', '반', '번호'] : k === '시간' ? [hourTitle] : [k]);
    const orders = (l: string[]): string[][] => (l.length < 2 ? [l] : l.reduce((a: string[][], x) => a.concat(orders(l.filter((y) => y !== x)).map((r) => [x, ...r])), []));
    const paste = (order: string[], title: boolean): unknown[] =>
      readPaste(
        [...(title ? [order.map(head)] : []), ...[0, 1].map((i) => order.map((k) => cells[k](i)))].map((l) => l.map((c) => c.join('\t')).join('\t')).join('\n'),
        roster
      ).map((r) => [r.kind, r.student && r.student.name, r.h]);
    const who = (h?: number): unknown[] => [['ok', '강이루', h], ['ok', '고아람', undefined]];
    const IDS = ['학번', '학년반번호', '번호'];

    it.each(['시간', '봉사시수', '인정 시간', 'H', '(h)', '봉사 시간(시간)'])("제목 줄이 있으면 '%s' 칸만 시간이다(첫 학생 4시간, 둘째 학생은 빈칸)", (h) => {
      hourTitle = h;
      IDS.forEach((id) => [[id, '이름', '시간'], [id, '이름', '시간', '비고']].forEach((set) =>
        orders(set).forEach((o) => {
          expect([o.join(' '), paste(o, true)]).toEqual([o.join(' '), who(4)]);
          expect([`연번 ${o.join(' ')}`, paste(['연번', ...o], true)]).toEqual([`연번 ${o.join(' ')}`, who(4)]);
        })
      ));
    });
    it('제목 줄은 있는데 시간 칸이 없으면 번호를 시간으로 넣지 않는다', () => {
      IDS.forEach((id) => [[id, '이름'], [id, '이름', '비고']].forEach((set) =>
        orders(set).forEach((o) => {
          // 번호가 이름 앞이면 줄 끝에 숫자가 없으니 시간도 없다
          expect([o.join(' '), paste(o, true)]).toEqual([o.join(' '), who()]);
          expect([`연번 ${o.join(' ')}`, paste(['연번', ...o], true)]).toEqual([`연번 ${o.join(' ')}`, who()]);
        })
      ));
    });
    it.each<[string, number | undefined]>([
      ['학번 이름', undefined], ['이름 학번', undefined], ['학년반번호 이름', undefined], ['이름 학년반번호', undefined], ['번호 이름', undefined],
      ['학번 이름 시간', 4], ['이름 학번 시간', 4], ['이름 시간 학번', 4], ['학년반번호 이름 시간', 4], ['이름 학년반번호 시간', 4], ['이름 시간 학년반번호', 4], ['번호 이름 시간', 4], ['이름 번호 시간', 4],
      // 시간이 맨 앞이면 연번과 구별할 수 없어 읽지 않는다(번호를 시간으로 읽지도 않음)
      ['시간 이름 학번', undefined], ['시간 학번 이름', undefined], ['시간 이름 학년반번호', undefined], ['시간 학년반번호 이름', undefined], ['시간 번호 이름', undefined], ['시간 이름', undefined],
      ['연번 학년반번호 이름 시간', 4], ['연번 학년반번호 이름', undefined], ['연번 학번 이름', undefined], ['연번 학번 이름 시간', 4], ['연번 이름 학번', undefined]
    ])('제목 줄이 없을 때: %s', (o, h) => {
      expect(paste(o.split(' '), false)[0]).toEqual(['ok', '강이루', h]);
      if (!/시간/.test(o)) expect(paste(o.split(' '), false)[1]).toEqual(['ok', '고아람', undefined]);
    });
    it('시간 칸이 아닌 숫자·읽지 못한 시간은 넣지 않았다고 알린다', () => {
      const odd = (x: string): unknown => { const r = readPaste(x, roster)[0]; return [r.student && r.student.name, r.h, r.odd]; };
      expect(odd('성명\t학번\t횟수\n강이루\t10401\t4')).toEqual(['강이루', undefined, '4']);
      expect(odd('성명\t학번\t봉사시수\n강이루\t10401\t4.5')).toEqual(['강이루', undefined, '4.5']);
      expect(odd('성명\t시작 시간\t종료 시간\t인정시간\n강이루\t13:00\t16:00\t3')).toEqual(['강이루', 3, undefined]);
      expect(odd('1학년 4반 12월 봉사 명단\n10401 강이루 3')).not.toContain('차은호');
    });
  });
  it('한 줄에 학번이 여럿이어도 읽는다', () => {
    expect(readPaste('10401, 10402, 10403', roster).map((r) => r.student && r.student.name)).toEqual(['강이루', '고아람', '남다솜']);
  });
  it('합치기: 이미 있으면 시간만 바꾸고 번호순', () => {
    expect(addStudents([cls14[2]], [{ ...cls14[2], h: 3 }, cls14[0]])).toEqual([cls14[0], { ...cls14[2], h: 3 }]);
    expect(studentDiff([cls14[0], cls14[1]], [cls14[1], cls14[2]])).toEqual({ added: [cls14[2]], gone: [cls14[0]] });
  });
});

describe('봉사활동: 저장 규칙', () => {
  it('다른 분이 먼저 고쳤으면 덮어쓰지 않고, 알림 기록·확인서는 잃지 않는다', () => {
    const base = vol();
    const cur = { ...base, told: { '1-4': { first: 'x' } }, certs: [{ name: 'a', url: 'https://a', at: '' }] };
    const next = upsertVol([cur], { ...base, hours: 5, certs: [{ name: 'b', url: 'https://b', at: '' }] }, base)[0];
    expect(next.hours).toBe(5);
    expect(next.told).toEqual(cur.told);
    expect(next.certs!.map((c) => c.name)).toEqual(['a', 'b']);
    expect(() => upsertVol([{ ...cur, hours: 7 }], { ...base, hours: 5 }, base)).toThrow(VolChangedError);
    expect(() => upsertVol([], base, base)).toThrow('지워졌습니다');
    expect(upsertVol([cur], base)).toHaveLength(1);
  });
  it('고칠 수 있는 분', () => {
    const me = { emails: ['snr@x'], admin: false, classes: ['1-4'] };
    expect(canEditVol(vol(), me)).toBe(true);
    expect(canEditVol(vol({ by: { name: 'a', email: 'z@x' } }), me)).toBe(false);
    expect(canEditVol(vol({ by: { name: 'a', email: 'z@x' }, own: '1-4' }), me)).toBe(true);
    expect(canEditVol(vol({ own: '1-5' }), me)).toBe(false);
    expect(canEditVol(vol({ by: { name: 'a', email: '' } }), { ...me, emails: [''] })).toBe(false);
  });
  it('반 엑셀에는 확정된 것만, 수식 글자는 막는다', () => {
    const rows = classBookRows([vol({ fixedAt: 'x', what: '=1+1' }), vol({ id: 'v2' })], '1-4', {});
    expect(rows).toHaveLength(1);
    expect(rows[0].cells.slice(0, 7)).toEqual(['10407', 7, '차은호', '환경지킴이', '2026.03.09.', '2026.12.18.', 10]);
    expect(rows[0].cells[9]).toBe("'=1+1");
  });
});

describe('봉사활동: 관리대장', () => {
  const act = (k: number, h = 2): IVol => vol({ id: `a${k}`, name: `활동 ${k}`, fixedAt: 'x', from: `2026-05-${String(k).padStart(2, '0')}`, to: '', hours: h, students: cls14 });
  it('날짜·장소 글자', () => {
    expect(regWhen({ from: '2026-09-01', to: '2027-01-08' }, 2026)).toBe('9.1.~2027.1.8.');
    expect(regPlace({ kind: '학교', place: '(학교)대진고등학교' })).toBe('(학교)대진고등학교');
    expect(regPlace({ kind: '개인', place: '새솔구립도서관' })).toBe('(개인)새솔구립도서관');
  });
  it('확정된 봉사만 넣고 빠진 활동을 알려 준다', () => {
    const r = registerStudents([act(1), vol({ id: 'z' })], '1-4', cls14);
    expect(r.students[0].acts).toHaveLength(1);
    expect(r.left.map((x) => [x.vol.id, x.count])).toEqual([['z', 1]]);
  });
  it('열다섯 줄을 넘으면 다음 쪽', () => {
    const acts = registerStudents(Array.from({ length: 17 }, (_, i) => act(i + 1)), '1-4', cls14).students[0].acts;
    expect(planRegPages(acts, 2026).map((p) => p.length)).toEqual([15, 2]);
  });
  it('활동 줄 열다섯 줄의 글자·문단 모양이 다음 쪽까지 모두 같다(양식 첫 줄만 가는 글꼴이던 것)', async () => {
    const { students } = registerStudents(Array.from({ length: 17 }, (_, i) => act(i + 1)), '1-4', cls14.slice(0, 2));
    const r = await fillRegister({ year: 2026, grade: 1, cls: 4, teacher: '민하늬', students });
    expect(r.pages).toBe(4);
    const xml = await (await JSZip.loadAsync(r.data)).file('Contents/section0.xml')!.async('string');
    const looks: { [c: string]: string[] } = {};
    let cells = 0;
    (xml.match(/<hp:tc [\s\S]*?<\/hp:tc>/g) || []).forEach((tc) => {
      const m = /colAddr="(\d+)" rowAddr="(\d+)"/.exec(tc)!;
      if (Number(m[2]) < 5 || Number(m[2]) > 19) return;
      cells++;
      const k = (tc.match(/(?:paraPr|style|charPr)IDRef="\d+"/g) || []).join(' ');
      const l = (looks[m[1]] = looks[m[1]] || []);
      if (l.indexOf(k) < 0) l.push(k);
    });
    expect(cells).toBe(4 * 15 * 6);
    expect(Object.keys(looks).map((c) => looks[c].length)).toEqual([1, 1, 1, 1, 1, 1]);
    // 날짜·장소·내용 칸의 글꼴이 연번 칸과 같다
    const { REGISTER_FORM } = await import('./volunteerForm');
    const head = await (await JSZip.loadAsync(REGISTER_FORM, { base64: true })).file('Contents/header.xml')!.async('string');
    const font = (k: string): string => {
      const id = /charPrIDRef="(\d+)"/.exec(k)![1];
      const c = new RegExp(`<hh:charPr id="${id}"[\\s\\S]*?</hh:charPr>`).exec(head)![0];
      return [/height="\d+" textColor="[^"]+"/, /<hh:fontRef [^>]*>/].map((x) => x.exec(c)![0]).join(' ');
    };
    [1, 2, 3, 4, 5].forEach((c) => expect(font(looks[c][0])).toBe(font(looks[0][0])));
  });
  it('양식에 채운다: 누계·총 시간, 태그 막기, 학생마다 새 쪽', async () => {
    const { students } = registerStudents([act(1, 3), act(2, 4), vol({ id: 'p', kind: '개인', place: '새솔<관>', fixedAt: 'x', from: '2026-07-01', to: '', hours: 2, students: [cls14[0]] })], '1-4', cls14.slice(0, 2));
    const r = await fillRegister({ year: 2026, grade: 1, cls: 4, teacher: '민하늬', students });
    expect(r.pages).toBe(2);
    const zip = await JSZip.loadAsync(r.data);
    expect(Object.keys(zip.files)[0]).toBe('mimetype');
    const xml = await zip.file('Contents/section0.xml')!.async('string');
    expect(xml).toContain('총 ( 9 )시간');
    expect(xml).toContain('총 ( 7 )시간');
    expect(xml).toContain('(개인)새솔&lt;관&gt;');
    expect(xml).toContain('1번 강이루');
    expect(xml).toContain('지도교사 서명 :    민하늬   (인)');
    expect(xml.split('pageBreak="1"').length - 1).toBe(1);
    expect((xml.match(/<hp:tbl /g) || []).length).toBe(2);
    expect(xml).not.toContain('홍길동');
    await expect(fillRegister({ year: 2026, grade: 1, cls: 4, teacher: '', students: [] })).rejects.toThrow('학생이 없습니다');
  });
});

describe('봉사활동: 관리대장 두 번째 양식(반 전체를 한 표에)', () => {
  const A = (name: string, from: string, to: string, h: number, kind: string = '학교', place: string = '(학교)대진고등학교'): IRegAct => ({ name, from, to, h, kind, place, what: '내용' });
  const open2 = async (students: IRegStudent[], teacher: string = '민하늬'): Promise<{ xml: string; cells: { c: number; r: number; cs: number; rs: number; h: number; bf: string; t: string[] }[]; names: string[]; pages?: number }> => {
    const f = await fillRegister({ year: 2026, grade: 1, cls: 4, teacher, students }, 'class');
    const zip = await JSZip.loadAsync(f.data);
    const xml = await zip.file('Contents/section0.xml')!.async('string');
    const n = (re: RegExp, x: string): number => Number(re.exec(x)![1]);
    const cells = (xml.match(/<hp:tc [\s\S]*?<\/hp:tc>/g) || []).map((x) => ({
      c: n(/colAddr="(\d+)"/, x),
      r: n(/rowAddr="(\d+)"/, x),
      cs: n(/colSpan="(\d+)"/, x),
      rs: n(/rowSpan="(\d+)"/, x),
      h: n(/<hp:cellSz width="\d+" height="(\d+)"/, x),
      bf: /borderFillIDRef="(\d+)"/.exec(x)![1],
      t: (x.match(/<hp:p [\s\S]*?<\/hp:p>/g) || []).map((p) => (p.match(/<hp:t>([^<]*)/g) || []).map((y) => y.slice(6)).join(''))
    }));
    return { xml, cells, names: Object.keys(zip.files), pages: f.pages };
  };
  /** 표의 모든 자리가 한 번씩만 덮이는지 */
  const tiled = (cells: { c: number; r: number; cs: number; rs: number }[], rows: number): boolean => {
    const seen: { [k: string]: number } = {};
    cells.forEach((x) => {
      for (let r = x.r; r < x.r + x.rs; r++) for (let c = x.c; c < x.c + x.cs; c++) seen[`${r}.${c}`] = (seen[`${r}.${c}`] || 0) + 1;
    });
    return Object.keys(seen).length === rows * 11 && Object.keys(seen).every((k) => seen[k] === 1);
  };
  it('같은 이름 활동은 한 줄로 모으고 일자를 이어 적는다', () => {
    expect(classRows([A('헌혈', '2026-09-08', '', 4), A('이음독서', '2026-10-21', '2026-12-23', 8), A('헌혈', '2026-06-16', '2026-06-16', 4)], 2026)).toEqual([
      { name: '헌혈', when: '6/16, 9/8', h: 8 },
      { name: '이음독서', when: '10/21~12/23', h: 8 }
    ]);
    expect(classRows([A('새해', '2026-12-30', '2027-01-08', 2), A('새해', '2027-01-09', '', 1, '개인'), A('옛', '2025-12-30', '', 1)], 2026).map((r) => r.when)).toEqual(['2025/12/30', '12/30~1/8', '1/9']);
  });
  it('활동이 없음·하나·여럿인 학생을 채우고 칸이 빠짐없이 맞는다', async () => {
    const f = await open2([
      { num: 7, name: '차은<호>', acts: [A('헌혈', '2026-06-16', '', 4), A('이음독서', '2026-10-21', '2026-12-23', 8), A('헌혈', '2026-09-08', '', 4)] },
      { num: 2, name: '고아람', acts: [] },
      { num: 1, name: '강이루', acts: [A('도서관', '2026-03-09', '', 3, '개인', '(개인)새솔도서관')] }
    ]);
    const at = (r: number, c: number): string[] | undefined => (f.cells.filter((x) => x.r === r && x.c === c)[0] || { t: undefined }).t;
    // 위 6줄 + 1번 1줄 + 2번 빈 줄 + 7번 2줄 + 확인란
    expect(f.xml).toContain('rowCnt="11"');
    expect((f.xml.match(/<hp:tr>/g) || []).length).toBe(11);
    expect(tiled(f.cells, 11)).toBe(true);
    expect([at(0, 7), at(1, 5), at(2, 5), at(3, 5)]).toEqual([['1학년    4반'], ['2026. 3. 9. ~ 2026. 12. 23.'], ['새솔도서관, 대진고등학교'], ['도서관, 헌혈, 이음독서']]);
    expect([0, 1, 2, 3, 4, 5, 6, 8, 9, 10].map((c) => at(6, c)!.join('/'))).toEqual(['1', '4', '1', '강이루', '참가', '도서관', '3/9', '3시간', '', '']);
    expect([0, 1, 2, 3, 4, 5, 6, 8, 9, 10].map((c) => at(7, c)!.join('/'))).toEqual(['1', '4', '2', '고아람', '', '', '', '', '', '']);
    expect([0, 1, 2, 3, 4, 5, 6, 8, 9, 10].map((c) => at(8, c)!.join('/'))).toEqual(['1', '4', '7', '차은&lt;호&gt;', '참가', '헌혈', '6/16, 9/8', '8시간', '', '누적/16시간']);
    expect([5, 6, 8].map((c) => at(9, c)!.join('/'))).toEqual(['이음독서', '10/21~12/23', '8시간']);
    expect(at(9, 3)).toBeUndefined();
    expect(at(10, 5)).toEqual(['지도교사 성명         민하늬      (인)']);
    // 합친 칸의 높이 = 줄 높이의 합
    const span = f.cells.filter((x) => x.r === 8 && x.c === 3)[0];
    expect([span.rs, span.h]).toEqual([2, f.cells.filter((x) => x.c === 5 && (x.r === 8 || x.r === 9)).reduce((a, x) => a + x.h, 0)]);
    // 확인란과 맞닿는 줄의 아래 테두리(두 줄)는 맨 끝 줄에만
    expect(f.cells.filter((x) => x.r > 5 && x.r < 10 && ['10', '11', '14'].indexOf(x.bf) >= 0).map((x) => `${x.r}.${x.c}`)).toEqual(['8.0', '8.1', '8.2', '8.3', '8.4', '8.9', '8.10', '9.5', '9.6', '9.8']);
    expect(f.names[0]).toBe('mimetype');
    expect(f.names).not.toContain('Preview/PrvImage.png');
    expect(f.pages).toBeUndefined();
    expect(f.xml).not.toMatch(/○|예시/);
  });
  it('학생 줄마다 글자·문단 모양이 같고 아래 두 줄 테두리 번호가 양식과 맞다', async () => {
    const f = await open2(Array.from({ length: 30 }, (_, i) => ({ num: i + 1, name: `가상${i}`, acts: Array.from({ length: i % 5 }, (__, k) => A(`활동 ${k}`, `2026-0${k + 3}-10`, '', 2)) })));
    const looks: { [c: string]: string[] } = {};
    (f.xml.match(/<hp:tc [\s\S]*?<\/hp:tc>/g) || []).forEach((tc) => {
      const m = /colAddr="(\d+)" rowAddr="(\d+)"/.exec(tc)!;
      if (Number(m[2]) < 6 || /확 인 란|지도교사/.test(tc)) return;
      (tc.match(/<hp:p [\s\S]*?<\/hp:p>/g) || []).forEach((p) => {
        const k = (p.match(/(?:paraPr|style|charPr)IDRef="\d+"/g) || []).join(' ');
        const l = (looks[m[1]] = looks[m[1]] || []);
        if (l.indexOf(k) < 0) l.push(k);
      });
    });
    expect(Object.keys(looks).map((c) => looks[c].length)).toEqual([1, 1, 1, 1, 1, 1, 1, 1, 1, 1]);
    const { CLASS_REGISTER_FORM } = await import('./volunteerClassForm');
    const head = await (await JSZip.loadAsync(CLASS_REGISTER_FORM, { base64: true })).file('Contents/header.xml')!.async('string');
    ['10', '11', '14'].forEach((id) => expect(new RegExp(`<hh:borderFill id="${id}"[\\s\\S]*?</hh:borderFill>`).exec(head)![0]).toMatch(/bottomBorder type="DOUBLE_SLIM"/));
  });
  it('긴 활동 이름·긴 이름·활동이 많은 반도 높이를 늘려 채운다', async () => {
    const f = await open2([
      { num: 1, name: '남궁가람빛나', acts: [A('교내 환경 보호 캠페인과 학급 분리수거 도우미 활동', '2026-03-09', '', 3)] },
      { num: 2, name: '고아람', acts: Array.from({ length: 40 }, (_, i) => A(`이름이 조금 긴 봉사활동 ${i}`, '2026-05-01', '', 1)) }
    ]);
    const h = (r: number, c: number): number => f.cells.filter((x) => x.r === r && x.c === c)[0].h;
    expect(h(6, 5)).toBeGreaterThan(2000);
    expect(h(3, 5)).toBeGreaterThan(2900);
    expect(h(3, 5)).toBeLessThan(7000);
    expect(f.cells.filter((x) => x.r === 3 && x.c === 5)[0].t[0]).toMatch(/ 외 \d+개$/);
    expect(tiled(f.cells, 6 + 41 + 1)).toBe(true);
    const total = Number(/<hp:sz width="\d+" widthRelTo="ABSOLUTE" height="(\d+)"/.exec(f.xml)![1]);
    expect(total).toBe(Array.from({ length: 48 }, (_, r) => Math.min(...f.cells.filter((x) => x.r === r && x.rs === 1).map((x) => x.h))).reduce((a, b) => a + b, 0));
  });
  it('확인란은 이름이 길어도 한 줄: 사이를 좁힌다', async () => {
    const sign = async (teacher: string): Promise<string[]> => (await open2([{ num: 1, name: '강이루', acts: [] }], teacher)).cells.slice(-1)[0].t;
    expect(await sign('남궁가람빛나')).toEqual(['지도교사 성명         남궁가람빛나      (인)']);
    expect(await sign('남궁가람빛나, 선우하늘바다누리')).toEqual(['지도교사 성명  남궁가람빛나, 선우하늘바다누리 (인)']);
  });
  it('봉사가 하나도 없으면 빈 양식, 학생이 없으면 막는다', async () => {
    const f = await open2([{ num: 1, name: '강이루', acts: [] }]);
    expect(f.xml).toContain('2026.    .    . ~');
    expect(tiled(f.cells, 8)).toBe(true);
    await expect(fillRegister({ year: 2026, grade: 1, cls: 4, teacher: '', students: [] }, 'class')).rejects.toThrow('학생이 없습니다');
  });
});

describe('봉사활동: 확인서 읽기', () => {
  const row = (...t: string[]): { c: number; text: string }[] => t.map((text, c) => ({ c, text }));
  const page: ICertPage = {
    rows: [
      row('학생 단체 봉사활동 확인서'),
      row('활동 일시 및\n시간', '2026년   3월    9일  ~  2026년   12월   18일   총 ( 10 또는 5 )시간'),
      row('활동 장소', '대진고등학교'),
      row('활동 영역', '이웃돕기 활동 (    )', '환경보호 활동 ( O )'),
      row('캠페인 활동 (    )', '기타 (    )'),
      row('활동 내용', '학교 환경 보호 캠페인 활동, 학급 분리수거'),
      row('활동인원 명부(개인별 시간 기록)'),
      row('학\n년', '반', '번\n호', '성명', '활동\n시간', '활동평가 및 특기사항', '학\n년', '반', '번\n호', '성명', '활동\n시간', '활동평가 및 특기사항'),
      row('1', '1', '5', '고은결', '10', '성실히 참여함.', '2', '4', '8', '문가람', '10', '성실히 참여함.'),
      row('1', '4', 'I', '차은호', '10', '성실히 참여함.', '2', '7', '22', '탁한멸', '10', '성실히 참여함.'),
      row('1', '10', '17', '도예준', '5', '성실히 참여함.', '', '', '', '', '', ''),
      row('위와 같이 단체 봉사 활동 확인서를 제출합니다.'),
      row('2026년 12월 23일')
    ]
  };
  it('학교 확인서 양식을 읽는다(제출일은 활동 날짜가 아니다)', () => {
    const r = interpretCert([page]);
    expect([r.from, r.to, r.hours, r.place, r.cat]).toEqual(['2026-03-09', '2026-12-18', undefined, '대진고등학교', '환경보호활동']);
    expect(r.what).toMatch('분리수거');
    expect(r.people.map((p) => p.name)).toEqual(['고은결', '문가람', '차은호', '탁한멸', '도예준']);
    expect(r.people[4]).toEqual({ g: 1, cls: 10, num: 17, name: '도예준', h: 5 });
  });
  it('명부 제목을 못 읽어도 칸 모양으로 읽고, 둘째 쪽도 이어 읽는다', () => {
    const r = interpretCert([{ rows: page.rows.filter((x) => x.length !== 12 || x[0].text === '1') }, { rows: [row('1', '4', '2', '고아람', '5', '')] }]);
    expect(r.people).toHaveLength(6);
  });
  it('스캔에서 읽어 조금 틀린 글도 풀어 읽는다', () => {
    const r = interpretCert([
      {
        rows: [
          row('활동 일시 및\n시간', '2026년 . 3월 . 9밀 ~ 2026년 .12월 .18일 . 총 ( 10 또는 5 )시간'),
          row('활동 장소', '내진 고등학교'),
          row('활동 내용'),
          row('활동 내용 학교 환경 보호 캠페인 활동\n     활동인원 명부(개인별 시간 기록)')
        ]
      }
    ]);
    expect([r.from, r.to, r.place, r.what]).toEqual(['2026-03-09', '2026-12-18', '대진고등학교', '학교 환경 보호 캠페인 활동']);
    expect(interpretCert([{ rows: [row('활동 장소: 새솔도서관'), row('기간 : 2026.5.2.~5.3.')] }])).toMatchObject({ place: '새솔도서관', from: '2026-05-02', to: '2026-05-03' });
  });
  it('날짜와 시간의 여러 모양', () => {
    expect(readWhen('2026. 10. 21. ~ 10. 22. (총 6시간)')).toEqual({ from: '2026-10-21', to: '2026-10-22', hours: 6 });
    expect(readWhen('2026년 11월 20일 09:00~13:00 (4시간)')).toEqual({ from: '2026-11-20', to: '', hours: 4 });
    expect(readWhen('2026-12-01 ~ 2027-01-08')).toEqual({ from: '2026-12-01', to: '2027-01-08' });
    expect(readWhen('2026. 12. 28. ~ 1. 3.')).toEqual({ from: '2026-12-28', to: '2027-01-03' });
    expect(readWhen('2026년 5월 2일 ~ 5일')).toEqual({ from: '2026-05-02', to: '2026-05-05' });
    expect(readWhen('2026년 13월 40일')).toEqual({ from: '', to: '' });
    expect(readWhen('10 또는 5 시간').hours).toBeUndefined();
    expect(readCat('기타 (  ) 캠페인 활동 ( ○ )')).toBe('캠페인활동');
  });
  it('끝나는 날의 달을 뺀 모양도 읽고, 뒤에 날이 더 있는데 못 읽으면 하루짜리로 보지 않는다(R4E-2)', () => {
    const fill = (t: string): string => {
      const r = interpretCert([{ rows: [[{ c: 0, text: '활동 일시' }, { c: 1, text: t }]] }]);
      const m = mergeCert(vol({ from: '', to: '' }), r, [], false).vol;
      return `${m.from}~${m.to}`;
    };
    ['2026. 3. 9.(월) ~ 13.(금) 총 10시간', '2026.3.9.~13. (10시간)', '2026-03-09 ~ 03-13', '2026. 3. 9. ~ 13. 10시간'].forEach((t) => expect([t, fill(t)]).toEqual([t, '2026-03-09~2026-03-13']));
    [
      '2026. 3. 9., 3. 14., 3. 21. 총 6시간', '2026년 3월 9일, 14일, 21일', '2026년 3월 9일(월), 3월 14일(토)', '2026. 3. 9.(월)\n3. 14.(토)', '2026.3.9, 14, 21', '2026. 3. 9.(월) 08:00~08:30, 3. 10.(화) 08:00~08:30',
      '2026.3.9~13', "2026. 3. 9. ~ '26. 3. 13.", '2026. 3. 9. ~ 2026. 2. 30.', '2026년 3월 9일 ~ 3일', '2026년 3월 9일부터 13일까지'
    ].forEach((t) => expect([t, fill(t)]).toEqual([t, '2026-03-09~']));
    // 하루짜리는 그대로 같은 날
    [
      '', ' 09:00~13:00 (4시간)', ' 13시~15시', ' 9시 30분 ~ 11시', ' 9~13시', ' 09.00~13.00', ' 5~7교시', ' (5, 6, 7교시)', ' (1일)', ', 1일 4시간', ', 30명', ' / 4시간', ' 1.5시간', ' (월), 2026학년도 봉사', ' 08:00-09:00', ' 1. 활동'
    ].forEach((x) => ['2026. 3. 9.', '2026년 3월 9일', '2026-03-09'].forEach((d) => expect([d + x, fill(d + x)]).toEqual([d + x, '2026-03-09~2026-03-09'])));
  });
  it('이미 읽히던 날짜 모양은 그대로 읽힌다', () => {
    const firsts = ['2026. 3. 9.', '2026.3.9.', '2026-03-09', '2026/3/9', '2026년 3월 9일', '2026. 3. 9.(월)', '2026년 . 3월 . 9밀'];
    const tails: [string, string][] = [
      [' ~ 2026. 3. 13.', '2026-03-13'], ['~2026-12-18', '2026-12-18'], [' ~ 3. 13.', '2026-03-13'], ['~3.13', '2026-03-13'], [' ~ 3월 13일(금)', '2026-03-13'], [' ~ 13일', '2026-03-13'],
      [' ~ 13일(금)', '2026-03-13'], [' - 3. 13.', '2026-03-13'], [' ~ 3/13', '2026-03-13'], [' ~ 1. 8.', '2027-01-08'], [' 13:00 ~ 3. 13. 15:00', '2026-03-13'], [' ~ 9일', '2026-03-09'], ['', ''], [' 09:00~13:00', '']
    ];
    const ends: [string, number | undefined][] = [['', undefined], [' 총 10시간', 10], [' (4시간)', 4], [' 총 ( 10 또는 5 )시간', undefined]];
    firsts.forEach((f) => tails.forEach((t) => ends.forEach((e) => expect([f + t[0] + e[0], readWhen(f + t[0] + e[0])]).toEqual([f + t[0] + e[0], { from: '2026-03-09', to: t[1], hours: e[1] }]))));
  });
  it('명단과 맞추기: 모두 같으면 자동, 한 칸만 다르면 이름으로, 이름이 다르면 물어본다', () => {
    const m = matchPeople(interpretCert([page]).people, roster);
    expect(m.map((x) => x.kind)).toEqual(['ok', 'ok', 'fix', 'ask', 'ok']);
    expect(m[2].note).toBe('번호가 1(으)로 적혀 있어 이름으로 찾아 1-4 7번으로 맞춤');
    expect(m[3].student!.name).toBe('탁한별');
    expect(undecided(m, {})).toBe(1);
    expect(undecided(m, { 3: '' })).toBe(0);
    expect(certStudents(m, { 3: '' }, roster)).toHaveLength(4);
    expect(certStudents(m, { 3: '20722' }, roster).map((s) => s.h)).toEqual([10, 10, 5, 10, 10]);
  });
  it('맞추기: 없는 학생·같은 이름·두 번 적힘', () => {
    expect(matchPerson({ g: 3, cls: 1, num: 1, name: '없는이' }, roster)).toMatchObject({ kind: 'ask', note: '명단에 없음(3-1 1번 없는이)' });
    expect(matchPerson({ name: '문가람' }, roster).note).toMatch('2명');
    expect(matchPerson({ g: 3, cls: 3, num: 3, name: '차은호' }, roster)).toMatchObject({ kind: 'ask', student: { num: 7 } });
    expect(matchPerson({ g: 1, cls: 4, num: 7, name: '' }, roster).note).toMatch('이름을 못 읽음');
    const twice = matchPeople([{ g: 1, cls: 4, num: 7, name: '차은호' }, { g: 1, cls: 4, num: 7, name: '차은호' }], roster);
    expect(twice.map((x) => x.kind)).toEqual(['ok', 'ask']);
  });
  it('빈칸만 채우고, 이미 적은 칸이 다르면 알려 준다', () => {
    const r = interpretCert([page]);
    const st = certStudents(matchPeople(r.people, roster), { 3: '' }, roster);
    const m = mergeCert(vol({ from: '', to: '2026-12-01', hours: 3, what: '', students: [cls14[0]] }), r, st, false);
    expect(m.vol.from).toBe('2026-03-09');
    expect(m.filled).toEqual(['from', 'what', 'hours']);
    expect(m.differ).toEqual([{ label: '종료일자', key: 'to', now: '2026-12-01', cert: '2026-12-18' }]);
    expect(m.vol.students).toHaveLength(5);
    expect(mergeCert(vol({ students: [cls14[0]] }), r, st, true).vol.students).toHaveLength(4);
    expect(placeText('대진고등학교')).toBe('(학교)대진고등학교');
    expect(placeText('새솔도서관')).toBe('새솔도서관');
  });
  it('hwpx 표를 읽는다(칸 안의 표, 합친 칸, 특수 글자)', () => {
    const p = (t: string): string => `<hp:p id="0"><hp:run charPrIDRef="0"><hp:t>${t}</hp:t></hp:run></hp:p>`;
    const tc = (c: number, r: number, body: string): string => `<hp:tc name=""><hp:subList>${body}</hp:subList><hp:cellAddr colAddr="${c}" rowAddr="${r}"/><hp:cellSpan colSpan="1" rowSpan="1"/></hp:tc>`;
    const xml = `<hs:sec>${p('제목 &amp; 글')}<hp:p id="1"><hp:run><hp:tbl id="1"><hp:tr>${tc(0, 0, p('활동') + p('장소'))}${tc(2, 0, p('A&lt;B'))}</hp:tr><hp:tr>${tc(0, 1, `<hp:p><hp:run><hp:tbl id="2"><hp:tr>${tc(0, 0, p('속'))}</hp:tr></hp:tbl></hp:run></hp:p>`)}</hp:tr></hp:tbl></hp:run></hp:p></hs:sec>`;
    const rows = hwpxRows(xml);
    expect(rows[0]).toEqual([{ c: 0, text: '제목 & 글' }]);
    expect(rows[1]).toEqual([{ c: 0, text: '활동\n장소' }, { c: 2, text: 'A<B' }]);
    expect(rows[3]).toEqual([{ c: 0, text: '속' }]);
    // 시수표는 합친 칸의 글을 자리마다 되풀이하고 표 이름도 읽는다
    const big = tc(0, 0, p('1학년')).replace('colSpan="1" rowSpan="1"', 'colSpan="2" rowSpan="2"');
    const two = `<hp:tbl id="1"><hp:caption>${p('1학년 시수')}</hp:caption><hp:tr>${big}</hp:tr><hp:tr>${tc(2, 1, p('3'))}</hp:tr></hp:tbl>`;
    expect(hwpxRows(two, true)).toEqual([[{ c: 0, text: '1학년 시수' }], [{ c: 0, text: '1학년' }, { c: 1, text: '1학년' }], [{ c: 0, text: '1학년' }, { c: 1, text: '1학년' }, { c: 2, text: '3' }]]);
    expect(hwpxRows(two)).toEqual([[{ c: 0, text: '1학년' }], [{ c: 2, text: '3' }]]);
  });
  it('읽을 수 없는 파일은 까닭을 알려 준다', async () => {
    const f = (name: string, size = 3): File => ({ name, size, arrayBuffer: async () => new Uint8Array([1, 2, 3]).buffer }) as unknown as File;
    await expect(readCertFile(f('a.docx'))).rejects.toThrow('hwp, hwpx, pdf');
    await expect(readCertFile(f('a.hwpx'))).rejects.toThrow('열지 못했습니다');
    await expect(readCertFile(f('a.pdf', 1e9))).rejects.toThrow('너무 큽니다');
    setCertReaders(undefined);
    await expect(readCertFile(f('a.pdf'))).rejects.toThrow('직접 적어');
    setCertReaders(() => Promise.reject(new Error('x')));
    await expect(readCertFile(f('a.hwp'))).rejects.toThrow('받지 못했습니다');
    setCertReaders(async () => ({ hwpToHwpx: () => Promise.reject(new Error('x')) }) as never);
    await expect(readCertFile(f('a.hwp'))).rejects.toThrow('hwpx나 PDF로');
    setCertReaders(undefined);
  });
  it('그림에서 표의 칸을 찾는다(조금 기운 줄도)', () => {
    const w = 1200;
    const h = 700;
    const data = new Uint8Array(w * h).fill(250);
    const set = (x: number, y: number): void => {
      if (x >= 0 && x < w && y >= 0 && y < h) data[y * w + x] = 20;
    };
    // 5줄 6칸, 오른쪽으로 갈수록 3점 내려가는 기울기
    for (let r = 0; r <= 5; r++) for (let x = 100; x <= 1100; x++) for (let t = 0; t < 2; t++) set(x, 100 + r * 60 + t + Math.floor(((x - 100) * 3) / 1000));
    for (let c = 0; c <= 6; c++) for (let y = 100; y <= 405; y++) for (let t = 0; t < 2; t++) set(100 + Math.round((c * 1000) / 6) + t, y);
    const rows = cellRows(findCells({ data, w, h }), w);
    expect(rows.map((r) => r.length)).toEqual([6, 6, 6, 6, 6]);
    expect(peopleRowCount(rows)).toBe(5);
    expect(findCells({ data: new Uint8Array(w * h).fill(250), w, h })).toEqual([]);
  });
});

describe('봉사활동: 두 번째 점검에서 고친 것', () => {
  const at = '2026-12-20T00:00:00Z';
  it('전출한 학생의 번호를 이어받은 학생에게 봉사가 붙지 않는다', () => {
    const v = vol({ fixedAt: at, students: [{ id: '10401', name: '떠난이' }] });
    const c = classView(v, '1-4', cls14, {});
    expect(c.students).toHaveLength(0);
    expect(c.gone.map((s) => s.name)).toEqual(['떠난이']);
    expect(c.empty).toBe(true);
    expect(registerStudents([v], '1-4', cls14).students[0].acts).toHaveLength(0);
    // 정식 이름으로 적힌 학생은 같은 학생
    expect(classView(v, '1-4', [{ id: '10401', name: '가상', formalName: '떠난이' }], {}).students).toHaveLength(1);
    expect(addStudents([{ id: '10401', name: '떠난이', h: 3 }], [cls14[0]])).toEqual([cls14[0]]);
  });
  it('담당 화면: 전출생이 있어도 담임이 다 넣었으면 넣은 반, 내용이 바뀌면 다시 남은 반', () => {
    const v = vol({ fixedAt: at, students: [cls14[0], cls14[1]] });
    const now = [cls14[0]];
    const put = markPut({}, v, [cls14[0]], at);
    expect(classStatus(v, '1-4', cls14, { acts: [], put }).done).toBe(false);
    const ok = okMap([v], '1-4', now, put);
    expect(classStatus(v, '1-4', cls14, { acts: [], put, ok }).done).toBe(true);
    const w = { ...v, hours: 5 };
    const s = classStatus(w, '1-4', cls14, { acts: [], put, ok });
    expect(s).toMatchObject({ done: false, some: true });
    expect(s.rest.join()).toContain('넣은 뒤 내용이 바뀐 학생: 1번 강이루');
    expect(volChatHtml({ vol: w, cls: '1-4', kind: 'left', who: '서나래', year: 2026, rest: s.rest })).toContain('아래 학생만');
  });
  it('시간 칸: 소수·분·괄호가 섞이면 비워 두고, 붙여 넣은 줄은 알려 준다', () => {
    const page = (h: string): ICertPage[] => [{ rows: [['학년', '반', '번호', '성명', '활동시간'], ['1', '4', '1', '강이루', h]].map((r) => r.map((text, c) => ({ c, text }))) }] as unknown as ICertPage[];
    const h = (t: string): number | undefined => interpretCert(page(t)).people[0].h;
    expect(['2.5', '3시간 30분', '10(5)', '90분'].map(h)).toEqual([undefined, undefined, undefined, undefined]);
    expect(['4', '4시간', '1O'].map(h)).toEqual([4, 4, 10]);
    expect(readWhen('2026. 5. 2. 1.5시간').hours).toBeUndefined();
    expect(readWhen('2026. 5. 2. 총 2.5시간').hours).toBeUndefined();
    expect(readWhen('2026. 5. 2. 5시간').hours).toBe(5);
    expect(readIdLine('10401 강이루 4.5')).toEqual({ id: '10401', name: '강이루', odd: '4.5' });
    expect(readIdLine('10401 강이루 010-1234-5678').h).toBeUndefined();
    expect(readIdLine('10401 강이루 3/9').h).toBeUndefined();
    expect(readIdLine('10401 강이루 (5시간)').h).toBe(5);
    expect(readIdLine('10401 강이루 5시간 30분')).toMatchObject({ id: '10401', odd: '5시간 30분' });
    expect(readIdLine('10401 10').h).toBe(10);
  });
  it('저장: 응답만 끊긴 저장을 다시 눌러도 충돌로 보지 않고, 빈 값(undefined) 때문에 막히지도 않는다', () => {
    const base = vol({ hours: undefined });
    const file = JSON.parse(JSON.stringify(base)) as IVol;
    const next = { ...base, what: '고침', fixedAt: at };
    expect(upsertVol([file], next, base)[0].what).toBe('고침');
    const saved = { ...next, fixedAt: '2026-12-20T00:00:09Z' };
    expect(upsertVol([saved], next, base)[0].fixedAt).toBe(saved.fixedAt);
    expect(() => upsertVol([{ ...file, what: '남이 고침' }], next, base)).toThrow(VolChangedError);
  });
  it('확인서 시간이 적어 둔 시간과 다르면 알리고, 정하지 않은 학생이 남으면 확정하지 못한다', () => {
    const r = { from: '', to: '', place: '', what: '', cat: '', people: [], hours: 10 };
    expect(mergeCert(vol({ hours: 4 }), r, [], false).differ).toEqual([{ label: '시간', key: 'hours', now: '4', cert: '10' }]);
    const m = mergeCert(vol({ hours: 4, students: [cls14[0], cls14[1]] }), { ...r, hours: undefined }, [{ ...cls14[0], h: 7 }], false);
    expect(m.note).toContain('4시간 대신');
    expect(m.vol.students.map((s) => s.h)).toEqual([7, 4]);
    expect(missingOf(vol({ look: ['1-4 3번 남다솜'] }))).toEqual(['확인할 학생 1명']);
    expect(spreadHours(vol({ hours: 4, students: [cls14[0], { ...cls14[1], h: 2 }] })).students.map((s) => s.h)).toEqual([4, 2]);
  });
  it('번호를 이어받은 학생은 넣은 것으로 보지 않고, 옛 학생은 나이스에서 지울 학생으로', () => {
    const v = vol({ fixedAt: at, students: [cls14[0]] });
    const put = markPut({}, { ...v, students: [{ id: '10401', name: '떠난이' }] }, [{ id: '10401', name: '떠난이' }], at);
    const c = classView(v, '1-4', cls14, put);
    expect(c.removed.map((r) => r.mark.n)).toEqual(['떠난이']);
    expect(c.groups[0].students.map((s) => s.name)).toEqual(['강이루']);
  });
  it('채팅은 갔지만 파일에 못 적은 안내 기록은 다음 저장 때 화면 것으로 채운다', () => {
    const base = vol({ fixedAt: at, told: { '1-4': { first: at } } });
    const mine = { ...base, told: { '1-4': toldAfter(base, '1-4', 'fixed', at) }, what: '고침' };
    const out = upsertVol([base], mine, base)[0];
    expect(out.told!['1-4'].fixed).toBeTruthy();
    expect(out.told!['1-4'].first).toBe(at);
  });
  it('쉼표·괄호만 바뀌어도 바뀐 반으로 안다', () => {
    expect(clsSig(vol({ place: '가, 나', what: '다' }), '1-4')).not.toBe(clsSig(vol({ place: '가', what: '나, 다' }), '1-4'));
  });
});
