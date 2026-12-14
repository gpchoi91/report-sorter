import { IClassStudent, IEnrollMove, applyEnrollment, isActive, mergeClassStudents, parseStudentDetails, detailRows, rosterSheetYearOf, rosterYearOf, unmatchedMoves } from './myClass';
import { enrollSheetYear } from './timetable';
import { IStudent } from './classify';

/**
 * 1.70.0 학적변동 → 우리 반 명단 자동 반영 시험(사용자 요청: 가상의 전입·전출·전학 100번 정도).
 * 1부: 상황별 예시(들어옴·빠짐·예정·되돌림·다른 반·이상한 칸).
 * 2부: 무작위 학적변동 120가지를 만들어 '날짜 순으로 한 건씩 적용하는' 간단한 모형과 결과가 같은지 비교.
 */

const TODAY = '2026-12-10';
const R = (num: number, name: string, grade = 2, cls = 1): IStudent => ({ grade, cls, num, name, email: `26_${grade}${cls}${String(num).padStart(2, '0')}@s.kr` });
const roster: IStudent[] = [R(1, '가온'), R(2, '나래'), R(3, '다온'), R(4, '라희'), R(5, '마루'), R(1, '다른반', 2, 2)];
const base = (): IClassStudent[] => mergeClassStudents(roster, undefined, 2, 1);
const mv = (kind: string, id: string, name: string, date = '', inDate = ''): IEnrollMove => ({ kind, id, name, outDate: date, inDate });
const run = (moves: IEnrollMove[], list = base(), today = TODAY): IClassStudent[] => applyEnrollment(list, moves, 2, 1, today);
const active = (l: IClassStudent[]): string[] => l.filter(isActive).map((s) => s.name);
const byName = (l: IClassStudent[], n: string): IClassStudent | undefined => l.find((s) => s.name === n);

describe('학적변동 → 우리 반: 상황별', () => {
  it('기록이 없으면 그대로', () => {
    expect(active(run([]))).toEqual(['가온', '나래', '다온', '라희', '마루']);
    expect(active(run(undefined as unknown as IEnrollMove[]))).toHaveLength(5);
  });
  it('전출(지난 날짜) → 빠짐', () => {
    const l = run([mv('전출', '20102', '나래', '2026-12-01')]);
    expect(active(l)).not.toContain('나래');
    expect(byName(l, '나래')!.left).toEqual({ kind: '전출', date: '2026-12-01', src: '학적변동' });
  });
  it('전출(오늘) → 빠짐', () => {
    expect(byName(run([mv('전출', '20102', '나래', TODAY)]), '나래')!.left).toBeTruthy();
  });
  it('전출(앞날) → 아직 반 학생, leaving 표시', () => {
    const l = run([mv('전출', '20102', '나래', '2026-12-20')]);
    expect(active(l)).toContain('나래');
    expect(byName(l, '나래')!.leaving!.date).toBe('2026-12-20');
  });
  it('전학 → 빠짐(전출과 같음)', () => {
    expect(byName(run([mv('전학', '20103', '다온', '2026-12-02')]), '다온')!.left!.kind).toBe('전학');
  });
  it('자퇴·휴학 → 빠짐', () => {
    const l = run([mv('자퇴', '20104', '라희', '2026-11-01'), mv('휴학', '20105', '마루', '2026-11-02')]);
    expect(active(l)).toEqual(['가온', '나래', '다온']);
  });
  it('전입(지난 날짜, 명단에 없음) → 새 줄로 들어옴', () => {
    const l = run([mv('전입', '20106', '바다', '', '2026-12-05')]);
    const s = byName(l, '바다')!;
    expect(s).toMatchObject({ id: '20106', num: 6, grade: 2, cls: 1, noRoster: true });
    expect(s.joined).toEqual({ kind: '전입', date: '2026-12-05', src: '학적변동' });
    expect(active(l)).toContain('바다');
  });
  it('전입(앞날) → 줄은 보이지만 반 학생은 아님(coming)', () => {
    const l = run([mv('전입', '20106', '바다', '', '2026-12-24')]);
    expect(byName(l, '바다')!.coming).toBeTruthy();
    expect(active(l)).not.toContain('바다');
  });
  it('편입·재입학 → 들어옴', () => {
    const l = run([mv('편입', '20107', '사랑', '', '2026-12-01'), mv('재입학', '20108', '아라', '', '2026-12-01')]);
    expect(active(l)).toEqual(expect.arrayContaining(['사랑', '아라']));
  });
  it('전입 기록인데 이미 명단(계정)에 있음 → 줄을 더하지 않고 joined 표시만', () => {
    const l = run([mv('전입', '20105', '마루', '', '2026-12-01')]);
    expect(l.filter((s) => s.name === '마루')).toHaveLength(1);
    expect(byName(l, '마루')!.joined).toBeTruthy();
  });
  it('다른 반 학번 기록은 무시', () => {
    const l = run([mv('전출', '20201', '다른반', '2026-12-01'), mv('전입', '20209', '남의반', '', '2026-12-01')]);
    expect(active(l)).toHaveLength(5);
    expect(byName(l, '남의반')).toBeUndefined();
  });
  it('다른 학년 같은 반 번호(10102)는 무시', () => {
    expect(active(run([mv('전출', '10102', '나래', '2026-12-01')]))).toContain('나래');
  });
  it('학번은 같은데 이름이 다른 전출 기록 → 그 학생을 빼지 않음(오타·번호 재사용 대비)', () => {
    expect(active(run([mv('전출', '20102', '남이', '2026-12-01')]))).toContain('나래');
  });
  it('이름이 빈 전출 기록 → 학번만으로 뺌', () => {
    expect(active(run([mv('전출', '20102', '', '2026-12-01')]))).not.toContain('나래');
  });
  it('이름이 빈 전입 기록 → 줄을 만들지 않음', () => {
    expect(run([mv('전입', '20109', '', '', '2026-12-01')])).toHaveLength(5);
  });
  it('이름 띄어쓰기 차이는 같은 학생', () => {
    expect(active(run([mv('전출', '20102', '나 래', '2026-12-01')]))).not.toContain('나래');
  });
  it('학번에 글자·앞자리가 붙어도(26-20102, 2026 20102) 뒤 다섯 자리로', () => {
    expect(active(run([mv('전출', '26-20102', '나래', '2026-12-01')]))).not.toContain('나래');
    expect(active(run([mv('전출', '2026 20103', '다온', '2026-12-01')]))).not.toContain('다온');
  });
  it('엉터리 학번·구분은 무시', () => {
    const l = run([mv('전출', 'abc', '나래', '2026-12-01'), mv('전출', '29902', '나래', '2026-12-01'), mv('졸업', '20102', '나래', '2026-12-01'), mv('', '20102', '나래', '2026-12-01')]);
    expect(active(l)).toHaveLength(5);
  });
  it('구분 앞뒤 공백 → 알아봄', () => {
    expect(active(run([mv(' 전출 ', '20102', '나래', '2026-12-01')]))).not.toContain('나래');
  });
  it('날짜가 빈 전출 → 이미 지난 것으로 보고 뺌', () => {
    expect(byName(run([mv('전출', '20102', '나래', '')]), '나래')!.left!.date).toBe('');
  });
  it('전출 뒤 재입학(더 늦은 날짜) → 다시 반 학생', () => {
    const l = run([mv('전출', '20102', '나래', '2026-09-01'), mv('재입학', '20102', '나래', '', '2026-11-01')]);
    expect(active(l)).toContain('나래');
    expect(byName(l, '나래')!.joined!.kind).toBe('재입학');
  });
  it('재입학 뒤 다시 전출(더 늦은 날짜) → 빠짐', () => {
    const l = run([mv('재입학', '20102', '나래', '', '2026-10-01'), mv('전출', '20102', '나래', '2026-11-20')]);
    expect(active(l)).not.toContain('나래');
  });
  it('엑셀 줄 순서가 뒤섞여도 날짜가 늦은 기록이 이긴다', () => {
    const l = run([mv('전출', '20102', '나래', '2026-11-20'), mv('재입학', '20102', '나래', '', '2026-10-01')]);
    expect(active(l)).not.toContain('나래');
  });
  it('같은 날 두 기록 → 아래 줄(나중에 적은 것)이 이긴다', () => {
    expect(active(run([mv('전출', '20102', '나래', '2026-12-01'), mv('재입학', '20102', '나래', '', '2026-12-01')]))).toContain('나래');
    expect(active(run([mv('재입학', '20102', '나래', '', '2026-12-01'), mv('전출', '20102', '나래', '2026-12-01')]))).not.toContain('나래');
  });
  it('전입했다가 같은 학년도에 전출 → 줄은 보이지만 빠짐', () => {
    const l = run([mv('전입', '20106', '바다', '', '2026-10-01'), mv('전출', '20106', '바다', '2026-11-01')]);
    expect(byName(l, '바다')).toBeUndefined(); // 명단에 없던 학생의 마지막 기록이 전출이면 줄을 만들지 않음
    expect(active(l)).toHaveLength(5);
  });
  it('빠진 학생 번호를 새 전입생이 받음 → 둘 다 보이고 새 학생만 반 학생', () => {
    const l = run([mv('전출', '20102', '나래', '2026-11-01'), mv('전입', '20102', '새봄', '', '2026-12-01')]);
    expect(active(l)).toEqual(['가온', '새봄', '다온', '라희', '마루']);
    expect(byName(l, '나래')!.left).toBeTruthy();
  });
  it('여러 학생 한꺼번에(전출 2, 전입 2, 예정 1)', () => {
    const l = run([
      mv('전출', '20101', '가온', '2026-12-01'),
      mv('전학', '20104', '라희', '2026-12-03'),
      mv('전입', '20106', '바다', '', '2026-12-04'),
      mv('전입', '20107', '사랑', '', '2026-12-08'),
      mv('전출', '20105', '마루', '2026-12-31')
    ]);
    expect(active(l)).toEqual(['나래', '다온', '마루', '바다', '사랑']);
    expect(byName(l, '마루')!.leaving).toBeTruthy();
  });
  it('결과는 번호 순', () => {
    const l = run([mv('전입', '20109', '자두', '', '2026-12-01'), mv('전입', '20106', '바다', '', '2026-12-01')]);
    expect(l.map((s) => s.num)).toEqual([1, 2, 3, 4, 5, 6, 9]);
  });
  it('원래 목록을 바꾸지 않는다(새 배열·새 객체)', () => {
    const b = base();
    run([mv('전출', '20102', '나래', '2026-12-01')], b);
    expect(b.every((s) => !s.left)).toBe(true);
  });
  it('같은 목록에 다시 적용해도 지난 표시가 남지 않는다', () => {
    const once = run([mv('전출', '20102', '나래', '2026-12-01')]);
    const again = run([], once);
    expect(active(again)).toContain('나래');
  });
});

describe('학적변동 → 우리 반: 담임이 직접 정한 명단 상태(mark)', () => {
  const withMark = (num: number, mark: '빠짐' | '유지'): IClassStudent[] => base().map((s) => (s.num === num ? { ...s, mark } : s));
  it("'빠짐' → 학적변동 기록이 없어도 빠짐(담임)", () => {
    const l = run([], withMark(3, '빠짐'));
    expect(byName(l, '다온')!.left).toEqual({ kind: '빠짐', date: '', src: '담임' });
  });
  it("'빠짐' + 전출 예정 → 지금 빠짐", () => {
    const l = run([mv('전출', '20103', '다온', '2026-12-30')], withMark(3, '빠짐'));
    expect(active(l)).not.toContain('다온');
    expect(byName(l, '다온')!.leaving).toBeUndefined();
  });
  it("'유지' → 학적변동이 전출이라 해도 남김", () => {
    const l = run([mv('전출', '20103', '다온', '2026-12-01')], withMark(3, '유지'));
    expect(active(l)).toContain('다온');
    expect(byName(l, '다온')!.left).toBeUndefined();
  });
  it("'유지' → 전출 예정 표시도 지움", () => {
    expect(byName(run([mv('전출', '20103', '다온', '2026-12-30')], withMark(3, '유지')), '다온')!.leaving).toBeUndefined();
  });
  it("'빠짐'인 학생이 나중에 재입학 기록 → 담임 표시가 먼저(빠짐 유지)", () => {
    const l = run([mv('재입학', '20103', '다온', '', '2026-12-05')], withMark(3, '빠짐'));
    expect(active(l)).not.toContain('다온');
  });
  it('명단 상태는 학생 정보 파일에 저장·읽기 왕복된다', () => {
    const rows = detailRows([
      { id: '20101', grade: 2, cls: 1, num: 1, name: '가온', mark: '빠짐' },
      { id: '20102', grade: 2, cls: 1, num: 2, name: '나래', mark: '유지' },
      { id: '20103', grade: 2, cls: 1, num: 3, name: '다온' }
    ]);
    const back = parseStudentDetails(rows).list;
    expect(back.map((s) => s.mark)).toEqual(['빠짐', '유지', undefined]);
  });
  it("모르는 명단 상태 글자('퇴학?')는 무시", () => {
    const back = parseStudentDetails([
      ['학년', '반', '번호', '이름', '명단'],
      ['2', '1', '1', '가온', '퇴학?']
    ]).list;
    expect(back[0].mark).toBeUndefined();
  });
  it('명단 열이 없는 예전 파일도 읽힌다', () => {
    const back = parseStudentDetails([
      ['학년', '반', '번호', '이름'],
      ['2', '1', '1', '가온']
    ]).list;
    expect(back[0]).toMatchObject({ name: '가온' });
  });
  it('상세 파일의 mark는 계정 명단 학생에도 붙는다(합치기)', () => {
    const merged = mergeClassStudents(roster, [{ id: '20102', grade: 2, cls: 1, num: 2, name: '나래', mark: '빠짐' }], 2, 1);
    expect(active(run([], merged))).not.toContain('나래');
  });
});

// ---------------------------------------------------------------- 2부: 무작위 120가지

/** 고정 씨앗 난수(시험이 매번 같게) */
function rng(seed: number): () => number {
  let x = seed >>> 0;
  return () => {
    x = (x * 1664525 + 1013904223) >>> 0;
    return x / 4294967296;
  };
}

const IN = ['전입', '편입', '재입학'];
const OUT = ['전출', '전학', '자퇴', '휴학'];
const NAMES = ['가온', '나래', '다온', '라희', '마루', '바다', '사랑', '아라', '자두', '차오'];

/**
 * 간단한 모형: 학생(학번+이름)마다 기록을 날짜 순(같은 날은 엑셀 순서)으로 한 건씩 적용한다.
 * 오늘 이후 기록은 '예정'으로만 본다. 마지막 기록이 이긴다는 규칙을 다른 방식으로 다시 계산해 비교한다.
 */
function model(start: string[], moves: { kind: string; num: number; name: string; date: string }[]): { active: string[]; left: string[]; coming: string[]; leaving: string[] } {
  const inClass: { [n: string]: boolean } = {};
  start.forEach((n) => (inClass[n] = true));
  const leaving: string[] = [];
  const coming: string[] = [];
  const order = moves.map((m, i) => ({ ...m, i })).sort((a, b) => (a.date === b.date ? a.i - b.i : a.date < b.date ? -1 : 1));
  const last: { [n: string]: (typeof order)[number] } = {};
  order.forEach((m) => (last[m.name] = m));
  Object.keys(last).forEach((n) => {
    const m = last[n];
    const isIn = IN.indexOf(m.kind) >= 0;
    const future = m.date > TODAY;
    if (isIn) {
      if (future) coming.push(n);
      else inClass[n] = true;
    } else if (inClass[n] || start.indexOf(n) >= 0) {
      if (future) leaving.push(n);
      else inClass[n] = false;
    }
  });
  const left = start.filter((n) => inClass[n] === false);
  return {
    active: Object.keys(inClass)
      .filter((n) => inClass[n] && coming.indexOf(n) < 0)
      .sort(),
    left: left.sort(),
    coming: coming.filter((n) => start.indexOf(n) < 0 || true).sort(),
    leaving: leaving.sort()
  };
}

describe('학적변동 → 우리 반: 무작위 120가지를 모형과 비교', () => {
  // 학생 이름마다 번호를 고정(같은 학번+이름 = 같은 학생)
  const numOf = (n: string): number => NAMES.indexOf(n) + 1;
  for (let k = 1; k <= 120; k++) {
    it(`상황 ${k}`, () => {
      const r = rng(k * 7919);
      const startN = 3 + Math.floor(r() * 4); // 처음 반 학생 3~6명
      const start = NAMES.slice(0, startN);
      const list = mergeClassStudents(
        start.map((n) => R(numOf(n), n)),
        undefined,
        2,
        1
      );
      const cnt = 1 + Math.floor(r() * 6);
      const moves: { kind: string; num: number; name: string; date: string }[] = [];
      for (let j = 0; j < cnt; j++) {
        const name = NAMES[Math.floor(r() * NAMES.length)];
        const dirIn = r() < 0.5;
        const kind = dirIn ? IN[Math.floor(r() * IN.length)] : OUT[Math.floor(r() * OUT.length)];
        const day = 1 + Math.floor(r() * 28);
        const month = r() < 0.8 ? 11 + Math.floor(r() * 2) : 9; // 대부분 11~12월, 가끔 9월
        const date = `2026-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
        moves.push({ kind, num: numOf(name), name, date });
      }
      // 명단에 없는 학생이 마지막에 나간 경우는 줄이 없어야 하므로 모형도 그렇게 본다
      const got = run(
        moves.map((m) => (IN.indexOf(m.kind) >= 0 ? mv(m.kind, `201${String(m.num).padStart(2, '0')}`, m.name, '', m.date) : mv(m.kind, `201${String(m.num).padStart(2, '0')}`, m.name, m.date))),
        list
      );
      const want = model(start, moves);
      expect(active(got).slice().sort()).toEqual(want.active);
      expect(
        got
          .filter((s) => !!s.left)
          .map((s) => s.name)
          .sort()
      ).toEqual(want.left);
      expect(
        got
          .filter((s) => !!s.leaving)
          .map((s) => s.name)
          .sort()
      ).toEqual(want.leaving);
      expect(
        got
          .filter((s) => !!s.coming)
          .map((s) => s.name)
          .sort()
      ).toEqual(want.coming);
      // 같은 학생이 두 줄로 나오지 않는다
      const names = got.map((s) => s.name);
      expect(new Set(names).size).toBe(names.length);
      // 빠진 학생·들어올 학생은 반 학생으로 세지 않는다
      got.filter((s) => s.left || s.coming).forEach((s) => expect(isActive(s)).toBe(false));
    });
  }
});

describe('검토 1회차 보강: 이름 빈 기록·번호 다시 쓰기·못 붙인 기록·명단 학년도', () => {
  it('이름 빈 전출: 그 학번 학생이 한 명이면 그 학생을 뺌', () => {
    const l = run([mv('전출', '20103', '', '2026-11-01')]);
    expect(active(l)).not.toContain('다온');
  });
  it('이름 빈 전출: 같은 학번이 둘(옛 학생 빠짐 + 새 학생)이면 아무도 안 뺌', () => {
    const l = run([mv('전출', '20103', '다온', '2026-10-01'), mv('전입', '20103', '새온', '', '2026-10-05'), mv('전출', '20103', '', '2026-11-01')]);
    expect(active(l)).toContain('새온');
    expect(byName(l, '다온')!.left).toBeTruthy();
  });
  it('이름 빈 전출 뒤 이름 있는 재입학: 같은 학생으로 보고 재입학이 이김', () => {
    const l = run([mv('전출', '20104', '', '2026-05-01'), mv('재입학', '20104', '라희', '', '2026-06-01')]);
    expect(active(l)).toContain('라희');
  });
  it('못 붙인 기록: 명단에서 이미 지운 전출생·번호를 이어받은 전입생은 알리지 않음', () => {
    const moves = [mv('전출', '20105', '마루', '2026-11-01'), mv('전입', '20105', '바다', '', '2026-11-03')];
    const l = run(moves, mergeClassStudents([R(1, '가온'), R(5, '바다')], undefined, 2, 1));
    expect(unmatchedMoves(l, moves, 2, 1)).toEqual([]);
  });
  it('상세 파일에 같은 학번 두 줄(빠진 학생+새 학생): 둘 다 읽고 이름대로 붙임', () => {
    const rows = detailRows([
      { id: '20105', grade: 2, cls: 1, num: 5, name: '마루', mark: '빠짐', phone: '010-1111-1111' },
      { id: '20105', grade: 2, cls: 1, num: 5, name: '바다', phone: '010-2222-2222' }
    ]);
    const p = parseStudentDetails(rows);
    expect(p.list.map((x) => x.name)).toEqual(['마루', '바다']);
    const l = applyEnrollment(mergeClassStudents([R(5, '바다')], p.list, 2, 1), [], 2, 1, TODAY);
    expect(byName(l, '바다')!.phone).toBe('010-2222-2222');
    expect(byName(l, '바다')!.mismatch).toBeUndefined();
    expect(byName(l, '마루')!.left).toBeTruthy();
    expect(active(l)).toEqual(['바다']);
  });
  it('번호 다시 쓰기: 빠진 학생과 새 학생이 따로 줄을 가짐', () => {
    const l = run([mv('전출', '20105', '마루', '2026-11-01'), mv('전입', '20105', '바다', '', '2026-11-03')]);
    expect(l.filter((s) => s.id === '20105').map((s) => s.name).sort()).toEqual(['마루', '바다']);
    expect(active(l)).toContain('바다');
    expect(active(l)).not.toContain('마루');
  });
  it('못 붙인 기록: 이름이 다른 전출만 나옴, 다른 반·들어오는 기록은 안 나옴', () => {
    const moves = [mv('전출', '20101', '가온A', '2026-11-01'), mv('전출', '20102', '나래', '2026-11-01'), mv('전출', '20201', '모름', '2026-11-01'), mv('전입', '20199', '새', '', '2026-11-01')];
    const l = run(moves);
    expect(unmatchedMoves(l, moves, 2, 1).map((m) => m.name)).toEqual(['가온A']);
  });
  it('명단 학년도: 기록 없음 = 지금, 2월에 미리 바꿈 = 다음 해, 3월인데 안 바꿈 = stale, 되돌린 기록은 무시', () => {
    const P = ['담임 명단', '학생 명단'];
    const mar = new Date(2027, 2, 2);
    const may = new Date(2027, 4, 2);
    const feb = new Date(2027, 1, 25);
    expect(rosterYearOf(undefined, 2026, feb)).toEqual({ year: 2026 });
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: P }], 2026, feb)).toEqual({ year: 2027 });
    // 시간표·동아리만 바꾼 기록은 명단 학년도로 안 셈
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: ['시간표', '동아리'] }], 2026, feb)).toEqual({ year: 2026 });
    // 3~4월인데 아직 안 바꿈 = stale, 5월부터는 지금 학년도(앱 밖에서 명단을 고친 학교)
    expect(rosterYearOf([{ year: 2026, status: 'done', parts: P }], 2027, mar)).toEqual({ year: 2027, stale: 2026 });
    expect(rosterYearOf([{ year: 2026, status: 'done', parts: P }], 2027, may)).toEqual({ year: 2027 });
    expect(rosterYearOf([{ year: 2025, status: 'done', parts: P }], 2027, mar)).toEqual({ year: 2027 });
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: P }, { year: 2026, status: 'done', parts: P }], 2027, mar)).toEqual({ year: 2027 });
    // 되돌림: 기록 전체 또는 명단 파일 보관본을 모두 되돌렸으면 안 셈
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: P, rolledBackAt: 'x' }], 2026, feb)).toEqual({ year: 2026 });
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: P, backups: [{ kind: 'roster', rolledBackAt: 'x' }, { kind: 'schedule' }] }], 2026, feb)).toEqual({ year: 2026 });
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: P, backups: [{ kind: 'roster' }, { kind: 'schedule', rolledBackAt: 'x' }] }], 2026, feb)).toEqual({ year: 2027 });
    expect(rosterYearOf([{ year: 2027, status: 'failed', parts: P }], 2026, feb)).toEqual({ year: 2026 });
    // 끝나지 않은 기록은 없는 것과 같다: 3·4월에는 지난 학년도 명단일 수 있다고 본다(검토 3회차 Z11)
    expect(rosterYearOf([{ year: 2027, status: 'running', parts: P }], 2027, mar)).toEqual({ year: 2027, stale: 2026, guess: true });
    expect(rosterYearOf([{ year: 2027, status: 'running', parts: P }], 2027, may)).toEqual({ year: 2027 });
  });
  it('명단 학년도: 기록이 없으면 학생 통합 자료 수강 시트의 학년도로 정한다(검토 2회차 Y1)', () => {
    const P = ['담임 명단', '학생 명단'];
    const mar = new Date(2027, 2, 2);
    const may = new Date(2027, 4, 2);
    const feb = new Date(2027, 1, 25);
    // 운영처럼 기록이 없고 3월 1일이 지나도록 아직 안 바꿈: 파일이 지난 학년도라 stale(5월이 지나도)
    expect(rosterYearOf(undefined, 2027, mar, 2026)).toEqual({ year: 2027, stale: 2026 });
    expect(rosterSheetYearOf(rosterYearOf(undefined, 2027, mar, 2026))).toBe(2026);
    expect(rosterYearOf([], 2027, may, 2026)).toEqual({ year: 2027, stale: 2026 });
    // 2월: 파일이 지금 학년도면 그대로
    expect(rosterYearOf(undefined, 2026, feb, 2026)).toEqual({ year: 2026 });
    // 앱 밖에서 새 학년도 파일로 바꿈(기록은 지난 학년도): 늦은 쪽(파일)
    expect(rosterYearOf([{ year: 2026, status: 'done', parts: P }], 2027, mar, 2027)).toEqual({ year: 2027 });
    // 학생 명단만 2월에 바꾸고 수강은 옛 학년도로 남음: 늦은 쪽(기록)
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: P }], 2026, feb, 2026)).toEqual({ year: 2027 });
    // 수강만 새 학년도로 바꾼 기록이 있으면 파일 학년도는 '학생' 시트 학년도가 아니다
    expect(rosterYearOf([{ year: 2027, status: 'done', parts: ['수업(수강)'] }], 2026, feb, 2027)).toEqual({ year: 2026 });
    // 값이 아니면 무시(학년도 칸이 빈 것과 같음: 3·4월이면 지난 학년도 명단일 수 있다고 봄)
    expect(rosterYearOf(undefined, 2027, mar, NaN)).toEqual({ year: 2027, stale: 2026, guess: true });
    expect(rosterYearOf(undefined, 2027, may, NaN)).toEqual({ year: 2027 });
  });
  it('명단 학년도: 기록도 수강 학년도도 없으면 3·4월에는 stale, 그 밖에는 지금 학년도(검토 3회차 Z11)', () => {
    expect(rosterYearOf(undefined, 2027, new Date(2027, 2, 2))).toEqual({ year: 2027, stale: 2026, guess: true });
    expect(rosterYearOf([], 2027, new Date(2027, 3, 30))).toEqual({ year: 2027, stale: 2026, guess: true });
    expect(rosterSheetYearOf(rosterYearOf([], 2027, new Date(2027, 3, 30)))).toBe(2026);
    expect(rosterYearOf([], 2027, new Date(2027, 4, 1))).toEqual({ year: 2027 });
    expect(rosterYearOf([], 2026, new Date(2027, 1, 20))).toEqual({ year: 2026 });
  });
  it('수강 시트 학년도 열: 가장 많은 값, 없으면 undefined', () => {
    const H = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
    expect(enrollSheetYear([H, [], [2026, 2, '1', '1반', 1, '가상학생01', '', 'a(3)', 'r'], ['2026', 2, '1', '1반', 2, '가상학생02', '', 'a(3)', 'r'], [2025, 2, '1', '1반', 3, '가상학생03', '', 'a(3)', 'r']])).toBe(2026);
    // 반반이면 이른(지난) 학년도(검토 3회차 Z11)
    expect(enrollSheetYear([H, [2027, 1, '1', '1반', 1, '가상학생01', '', 'a(3)', 'r'], [2026, 2, '1', '1반', 2, '가상학생02', '', 'a(3)', 'r']])).toBe(2026);
    expect(enrollSheetYear([H.slice(1)])).toBeUndefined();
    expect(enrollSheetYear([H])).toBeUndefined();
  });
  it('우리 반 화면: 명단 학년도로 시트를 고르고 지난 학년도 명단이면 반영 안 함', () => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const fs = require('fs');
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    const path = require('path');
    const src: string = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/MyClassView.tsx'), 'utf8');
    expect(src).toMatch(/const ry = rosterYearFor\(data\)/);
    expect(src).toMatch(/setEnrollState\('staleRoster'\)/);
    expect(src).toMatch(/canEdit = has \|\| detail\.state === 'none'/);
    expect(src).toMatch(/!x\.staleOf && !x\.left\)/);
  });
});
