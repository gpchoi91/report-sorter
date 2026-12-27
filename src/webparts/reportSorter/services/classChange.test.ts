import { absentFromTitle, buildNotices, dateFromTitle, parseChangeWorkbook, classSummary, noticeGroup, changeDates, nearestDate, noticeHtml, parseCover, parseDiff, remapDates, reminderHtml, remindFields, slotClass } from './classChange';
import { IScheduleGrid } from './schedule';

const today = new Date(2026, 11, 5); // 2026-12-05(토)

describe('classChange', () => {
  it('가까운 날짜', () => {
    expect(nearestDate(12, 1, today)).toBe('2026-12-01');
    expect(nearestDate(1, 5, today)).toBe('2027-01-05');
  });

  it('블록 수업은 반 수업이 아님', () => {
    expect(slotClass('105 국어')).toEqual({ grade: 1, cls: 5 });
    expect(slotClass('304 E_화작')).toBeUndefined();
  });

  it('보강수업 현황 읽기', () => {
    const rows = [
      ['임다상T 보강수업 현황'],
      ['날짜', '교시', '학반', '과목', '보강수업선생님'],
      ['12.7', '2', '102', '국어', '김철수'],
      [null, '3교시', '105', '국어', '박영희 선생님']
    ];
    const r = parseCover(rows, today)!;
    expect(r.absent).toBe('임다상');
    const cover = r.changes.filter((c) => c.kind === 'cover');
    expect(cover.map((c) => [c.date, c.period, c.teacher, c.grade, c.cls])).toEqual([
      ['2026-12-07', 2, '김철수', 1, 2],
      ['2026-12-07', 3, '박영희', 1, 5]
    ]);
    const hr = (g: number, c: number): string => `담임${g}${c}`;
    const ns = buildNotices(r.changes, hr);
    const names = ns.map((n) => n.name);
    expect(names).toEqual(expect.arrayContaining(['김철수', '박영희', '임다상', '담임12', '담임15']));
    const absent = ns.find((n) => n.name === '임다상')!;
    expect(noticeGroup(absent)).toBe('original');
    expect(noticeGroup(ns.find((n) => n.name === '김철수')!)).toBe('changed');
    expect(noticeGroup(ns.find((n) => n.name === '담임12')!)).toBe('homeroom');
    expect(absent.byDate['2026-12-07']).toHaveLength(2);
    // 담임에게는 결강 쪽(out)이 겹치지 않는다
    expect(ns.find((n) => n.name === '담임12')!.byDate['2026-12-07']).toEqual(['1학년 2반 2교시 · 임다상 선생님 → 김철수 선생님 보강']);
  });

  it('수업변경 시간표와 학기 시간표 비교', () => {
    const base: IScheduleGrid = {
      sheet: 't',
      title: '',
      kind: 'teacher',
      periods: 2,
      rows: [{ name: '김라상', slots: [{ day: 0, period: 1, text: '105 국어' }, { day: 1, period: 2, text: '102 국어' }] }]
    };
    const rows = [
      ['김라상', '월(7)', '화(8)', '수(9)', '목(10)', '금(11)'],
      ['1교시', '', '', '', '', ''],
      ['2교시', '', '102\n국어', '', '', '203 문학'],
      ['1-1', '월(7)', '화(8)', '수(9)', '목(10)', '금(11)'],
      ['1교시', 'x', '', '', '', '']
    ];
    const r = parseDiff(rows, base, today)!;
    expect(r.changes.map((c) => [c.date, c.period, c.kind])).toEqual([
      ['2026-12-07', 1, 'out'],
      ['2026-12-11', 2, 'in']
    ]);
    expect(changeDates(r.changes)).toEqual(['2026-12-07', '2026-12-11']);
    const moved = remapDates(r.changes, { '2026-12-07': '2026-12-08' });
    expect(moved[0].date).toBe('2026-12-08');
  });

  it('반 요약', () => {
    expect(classSummary([205, 102, 201, 105])).toBe('1학년 2반·5반, 2학년 1반·5반');
  });

  it('안내 문구에 앱 자동 발송·답장 불필요 안내', () => {
    const ns = buildNotices([{ date: '2026-12-07', period: 2, kind: 'cover', teacher: '김철수', other: '임다상', grade: 1, cls: 2 }], () => undefined);
    const html = noticeHtml(ns[0], '{이름} 선생님, 안녕하세요.', '문의: 김마상 선생님', '대진고 편의 기능');
    expect(html).toContain('김철수 선생님, 안녕하세요.');
    expect(html).toContain('12월 7일(월)');
    expect(html).toContain('📌 수업이 바뀌는 날과 반');
    expect(html).toContain('12월 7일(월) 1학년 2반');
    expect(reminderHtml(ns[0], '2026-12-07', '김마상')).toContain('1학년 2반 수업 변경이 있습니다');
    expect(html).toContain('대진고 편의 기능 앱에서 자동으로 보낸 안내');
    expect(html).toContain('답장하지 않으셔도 됩니다');
    expect(reminderHtml(ns[0], '2026-12-07', '김마상')).toContain('답장하지 않으셔도 됩니다');
    const f = remindFields(ns[0], 'a@b.c', '2026-12-07', '김마상');
    expect(f).toMatchObject({ NotifyDate: '2026-12-07', ToEmail: 'a@b.c', Sent: false });
  });
});

describe('보강수업 현황: 학교에서 실제로 받은 양식들', () => {
  const on = new Date(2026, 11, 21); // 2026-12-21(월)
  const covers = (r: ReturnType<typeof parseCover>): (string | number | undefined)[][] =>
    r!.changes.filter((c) => c.kind === 'cover').map((c) => [c.date, c.period, c.grade, c.cls, c.teacher, c.other]);

  it("제목이 '12월 24일 보강수업 현황'이고 날짜 칸에 결강 선생님 이름(12.24 고동현T)", () => {
    const rows = [
      ['12월 24일 보강수업 현황', '', '', ''],
      ['', '', '', ''],
      ['', '교시', '학반', '보강수업선생님'],
      ['고동현', '4', '205', '류학철'],
      ['', '6', '203', '김애숙']
    ];
    const r = parseCover(rows, on, ['고동현', '류학철', '김애숙'])!;
    expect(r.absent).toBe('고동현');
    expect(covers(r)).toEqual([
      ['2026-12-24', 4, 2, 5, '류학철', '고동현'],
      ['2026-12-24', 6, 2, 3, '김애숙', '고동현']
    ]);
    expect(r.changes.filter((c) => c.kind === 'out').map((c) => [c.teacher, c.other])).toEqual([
      ['고동현', '류학철'],
      ['고동현', '김애숙']
    ]);
    expect(r.warnings.join(' ')).not.toMatch(/결강 선생님|건너뜁니다|이어 읽었습니다/);
  });

  it('병합 칸이면 제목·이름이 옆·아래 칸에도 같은 글로 읽혀도 똑같이 읽음', () => {
    const t = '12월 24일 보강수업 현황';
    const rows = [[t, t, t, t], [], ['', '교시', '학반', '보강수업선생님'], ['고동현', '4', '205', '류학철'], ['고동현', '6', '203', '김애숙']];
    const r = parseChangeWorkbook([{ name: 'Sheet1', rows }], undefined, on);
    expect(r.absent).toBe('고동현');
    expect(covers(r)).toHaveLength(2);
  });

  it("'7월 13일 보강수업 현황' + 정형욱(날짜 칸) — 날짜는 제목에서", () => {
    const rows = [['7월 13일 보강수업 현황'], [], ['', '교시', '학반', '보강수업선생님'], ['정형욱', '4', '307', '윤효진'], ['', '5', '306D', '양설'], ['', '7', '310E', '이경미']];
    const r = parseCover(rows, new Date(2026, 6, 10))!;
    expect(r.absent).toBe('정형욱');
    expect(covers(r).map((c) => [c[0], c[1], c[4]])).toEqual([
      ['2026-07-13', 4, '윤효진'],
      ['2026-07-13', 5, '양설'],
      ['2026-07-13', 7, '이경미']
    ]);
  });

  it('제목에 이름이 있는 예전 양식(12.13 권창수T)은 그대로', () => {
    const rows = [
      ['권창수T 보강수업 현황'],
      [],
      ['', '교시', '학반', '보강수업선생님'],
      ['12.1', '2', '201', '김현숙'],
      ['', '3', '202', '태현호'],
      ['', '5', '204', '류학철'],
      ['12.2', '1', '205', '엄유진'],
      ['', '3', '203', '김애숙'],
      ['12.3', '1', '205', '김보경'],
      ['', '4', '203', '류학철'],
      ['', '6', '201', '이대휘'],
      ['', '7', '204', '김황섭']
    ];
    const r = parseCover(rows, new Date(2026, 11, 13))!;
    expect(r.absent).toBe('권창수');
    expect(covers(r).map((c) => c[0])).toEqual(['2026-12-01', '2026-12-01', '2026-12-01', '2026-12-02', '2026-12-02', '2026-12-03', '2026-12-03', '2026-12-03', '2026-12-03']);
    expect(r.changes.every((c) => (c.kind === 'cover' ? c.other : c.teacher) === '권창수')).toBe(true);
  });

  it("날짜 칸이 '6월 8일'(6.89 정형욱T)이고 반이 '306D'처럼 글자가 붙어도 그대로", () => {
    const rows = [
      ['정형욱T  보강수업 현황'],
      [],
      ['', '교시', '학반', '보강수업선생님'],
      ['6월 8일', '1', '308F', '강임영'],
      ['', '4', '307', '김종인'],
      ['', '5', '306D', '김곤선'],
      ['', '7', '310E', '임지예'],
      ['6월 9일', '1', '306D', '남은님'],
      ['', '4', '307', '김영연'],
      ['', '7', '310E', '최기쁨']
    ];
    const r = parseCover(rows, new Date(2026, 5, 5))!;
    expect(r.absent).toBe('정형욱');
    expect(covers(r).map((c) => [c[0], c[1], c[4]])).toEqual([
      ['2026-06-08', 1, '강임영'],
      ['2026-06-08', 4, '김종인'],
      ['2026-06-08', 5, '김곤선'],
      ['2026-06-08', 7, '임지예'],
      ['2026-06-09', 1, '남은님'],
      ['2026-06-09', 4, '김영연'],
      ['2026-06-09', 7, '최기쁨']
    ]);
  });

  it('한 시트에 결강 선생님 표가 옆·아래로 셋(5.28~6.2 이경희·윤효진·김곤선T): 표마다 결강 선생님을 따로', () => {
    const rows = [
      ['이경희T  보강수업 현황', '', '', '', '', '윤효진T  보강수업 현황'],
      [],
      ['', '교시', '학반', '보강수업선생님', '', '', '교시', '학반', '보강수업선생님'],
      ['5.28', '3', '206A', '조홍현', '', '5.29', '1', '204', '이주원'],
      ['5.29', '2', '206A', '김희주', '', '', '4', '203', '조명조'],
      [],
      [],
      ['김곤선T  보강수업 현황'],
      [],
      ['', '교시', '학반', '보강수업선생님'],
      ['6.1', '2', '309', '박병호'],
      ['', '4', '308', '현민정'],
      ['6.2', '3', '302', '배현경']
    ];
    const r = parseCover(rows, new Date(2026, 4, 25))!;
    expect(r.absent).toBe('이경희, 윤효진, 김곤선');
    expect(covers(r).map((c) => [c[0], c[1], c[4], c[5]])).toEqual([
      ['2026-05-28', 3, '조홍현', '이경희'],
      ['2026-05-29', 2, '김희주', '이경희'],
      ['2026-05-29', 1, '이주원', '윤효진'],
      ['2026-05-29', 4, '조명조', '윤효진'],
      ['2026-06-01', 2, '박병호', '김곤선'],
      ['2026-06-01', 4, '현민정', '김곤선'],
      ['2026-06-02', 3, '배현경', '김곤선']
    ]);
    expect(r.warnings.join(' ')).not.toMatch(/건너뜁니다|이어 읽었습니다/);
  });

  it('검토 1회차: 예전 코드가 읽던 모양은 그대로', () => {
    const at = new Date(2026, 11, 13);
    // 보강 칸에 '수업'이 든 줄 뒤도 계속 읽음
    const a = parseCover([['권창수T 보강수업 현황'], [], ['', '교시', '학반', '보강수업선생님'], ['12.1', '2', '201', '김현숙'], ['', '7교시(방과후수업)', '202', '태현호'], ['12.2', '1', '205', '엄유진']], at)!;
    expect(covers(a).map((c) => c[4])).toEqual(['김현숙', '엄유진']);
    expect(a.warnings.join(' ')).toContain('5번째 줄');
    // 제목과 머리줄 사이 안내 줄
    const b = parseCover([['권창수T 보강수업 현황'], ['※ 보강수업 후 출석부에 서명해 주세요'], ['', '교시', '학반', '보강수업선생님'], ['12.1', '2', '201', '김현숙']], at)!;
    expect(b.absent).toBe('권창수');
    // 제목이 표 왼쪽 칸에
    const c = parseCover([['권창수T 보강수업 현황'], [], ['', '날짜', '교시', '학반', '보강수업선생님'], ['', '12.1', '2', '201', '김현숙']], at)!;
    expect(c.absent).toBe('권창수');
    expect(covers(c)).toHaveLength(1);
    // 두 줄짜리 머리(세로 병합)
    const d = parseCover([['권창수T 보강수업 현황'], [], ['날짜', '교시', '학반', '보강수업선생님'], ['날짜', '교시', '학반', '보강수업선생님'], ['12.1', '2', '201', '김현숙']], at)!;
    expect(covers(d).map((x) => x[5])).toEqual(['권창수']);
    // 요일 칸이 끼어도 날짜는 왼쪽 첫 칸
    const e = parseCover([['권창수T 보강수업 현황'], ['', '요일', '교시', '학반', '보강수업선생님'], ['12.1', '화', '2', '201', '김현숙']], at)!;
    expect(covers(e).map((x) => x[0])).toEqual(['2026-12-01']);
    // 날짜 칸 없이 옆으로 붙은 두 표
    const f = parseCover([['교시', '학반', '보강수업선생님', '교시', '학반', '보강수업선생님'], ['4', '205', '류학철', '2', '201', '김현숙']], at)!;
    expect(f.changes.filter((x) => x.kind === 'cover').map((x) => [x.period, x.cls, x.teacher])).toEqual([]);
    // 쪽 번호는 날짜가 아님
    const g = parseCover([['권창수T 보강수업 현황 (1/2)'], ['', '교시', '학반', '보강수업선생님'], ['', '2', '201', '김현숙'], ['12.1', '3', '202', '태현호']], at)!;
    expect(covers(g).map((x) => x[4])).toEqual(['태현호']);
  });

  it('검토 1회차: 제목이 날짜인 양식에서 날짜 칸의 요일·까닭은 선생님 이름이 아님, 시간표가 있으면 시간표의 선생님만', () => {
    const t = '12월 24일 보강수업 현황';
    const head = ['', '교시', '학반', '보강수업선생님'];
    const a = parseCover([[t], head, ['고동현', '4', '205', '류학철'], ['오후', '6', '203', '김애숙']], on)!;
    expect(a.absent).toBe('고동현');
    expect(covers(a).map((c) => c[5])).toEqual(['고동현', '고동현']);
    const b = parseCover([[t], head, ['목요일', '4', '205', '류학철']], on)!;
    expect(b.absent).toBeUndefined();
    const c = parseCover([[t], head, ['고동현(출장)', '4', '205', '류학철'], ['출장', '6', '203', '김애숙']], on, ['고동현', '류학철', '김애숙'])!;
    expect(c.absent).toBe('고동현');
    const d = parseCover([[t], head, ['홍길순', '4', '205', '류학철']], on, ['고동현', '류학철'])!;
    expect(d.absent).toBeUndefined();
    expect(covers(d)).toHaveLength(1);
  });

  it('검토 2회차: 넓은 표, 제목에 낀 요일·까닭, 표 가운데 안내 줄, 예시 줄', () => {
    const at = new Date(2026, 11, 13);
    // 날짜가 교시에서 멀고 보강 칸도 멀리
    const a = parseCover([['권창수T 보강수업 현황'], ['날짜', '요일', '결강교사', '과목', '학반', '교시', '보강교사'], ['12.1', '화', '권창수', '국어', '201', '2', '김현숙']], at)!;
    expect(covers(a).map((c) => [c[0], c[4]])).toEqual([['2026-12-01', '김현숙']]);
    const b = parseCover([['권창수T 보강수업 현황'], ['날짜', '교시', '학년', '학반', '과목', '결강교사', '결강사유', '시간', '보강교사'], ['12.1', '2', '2', '201', '국어', '권창수', '출장', '', '김현숙']], at)!;
    expect(covers(b).map((c) => c[4])).toEqual(['김현숙']);
    // 제목에 요일이 끼어도 결강 선생님은 표 맨 왼쪽 칸에서
    const head = ['', '교시', '학반', '보강수업선생님'];
    const c = parseCover([['12월 24일 목요일 보강수업 현황'], head, ['고동현', '4', '205', '류학철']], on, ['고동현', '류학철'])!;
    expect(c.absent).toBe('고동현');
    expect(absentFromTitle('고동현 선생님 출장 보강수업 현황')).toBe('고동현');
    // 날짜 제목 + 요일 칸
    const d = parseCover([['12월 24일 보강수업 현황'], ['', '요일', '교시', '학반', '보강교사'], ['고동현', '목', '4', '205', '류학철']], on)!;
    expect(d.absent).toBe('고동현');
    // 표 가운데 안내 줄 뒤도 읽음
    const e = parseCover([['권창수T 보강수업 현황'], head, ['12.1', '2', '201', '김현숙'], ['※ 보강수업 현황은 매일 갱신'], ['12.2', '1', '205', '엄유진']], at)!;
    expect(covers(e).map((x) => x[4])).toEqual(['김현숙', '엄유진']);
    // 예시 줄은 읽지 않음
    const f = parseCover([['12월 24일 보강수업 현황'], head, ['예시', '1', '101', '홍길동'], ['고동현', '4', '205', '류학철']], on)!;
    expect(covers(f).map((x) => x[4])).toEqual(['류학철']);
    // 시간표에 없는 이름은 결강으로 보지 않고 알려 줌
    const g = parseCover([['12월 24일 보강수업 현황'], head, ['홍길순', '4', '205', '류학철']], on, ['고동현', '류학철'])!;
    expect(g.absent).toBeUndefined();
    expect(g.warnings.join(' ')).toContain("'홍길순'은(는) 학기 시간표에 없는 이름");
    expect(g.warnings.join(' ')).not.toContain('이어 읽었습니다');
    // 시간표를 못 읽었으면 왼쪽 칸 이름을 썼다고 알려 줌
    const h = parseCover([['12월 24일 보강수업 현황'], head, ['고동현', '4', '205', '류학철']], on)!;
    expect(h.warnings.join(' ')).toContain("'고동현'을(를) 결강 선생님으로 읽었습니다");
  });

  it('표준 양식(12-21부터): 날짜는 제목, 결강 선생님은 맨 왼쪽 칸, 여러 분이면 이름을 바꿔 이어서', () => {
    const t = '12월 24일 보강수업 현황';
    const rows = [[t, t, t, t], [], ['', '교시', '학반', '보강수업선생님'], ['고동현', '4', '205', '류학철'], ['', '6', '203', '김애숙'], ['정형욱', '2', '307', '윤효진'], ['', '5', '306', '양설'], ['', '', '', '']];
    const r = parseCover(rows, on, ['고동현', '류학철', '김애숙', '정형욱', '윤효진', '양설'])!;
    expect(r.absent).toBe('고동현, 정형욱');
    expect(covers(r).map((c) => [c[0], c[1], c[4], c[5]])).toEqual([
      ['2026-12-24', 4, '류학철', '고동현'],
      ['2026-12-24', 6, '김애숙', '고동현'],
      ['2026-12-24', 2, '윤효진', '정형욱'],
      ['2026-12-24', 5, '양설', '정형욱']
    ]);
    expect(r.warnings).toEqual([]);
    // 빈 양식(제목 '○월 ○일')은 읽을 것이 없음
    const blank = parseChangeWorkbook([{ name: 'Sheet1', rows: [['○월 ○일 보강수업 현황'], [], ['', '교시', '학반', '보강수업선생님']] }], undefined, on);
    expect(blank.changes).toEqual([]);
  });

  it('검토 3회차: 날짜 머리 여러 모양, 빈 보강 칸 알림, 왼쪽 칸 이름이 제목 이름보다 먼저', () => {
    const at = new Date(2026, 11, 13);
    for (const h of ['날 짜', '일자', '일시', '월/일', '날짜(요일)', 'Date', '보강일', '보강 날짜']) {
      const r = parseCover([['권창수T 보강수업 현황'], [h, '교시', '학반', '보강교사'], ['12.1', '2', '201', '김현숙']], at)!;
      expect(covers(r).map((c) => [c[0], c[4]])).toEqual([['2026-12-01', '김현숙']]);
    }
    const head = ['', '교시', '학반', '보강수업선생님'];
    const e = parseCover([['12월 24일 보강수업 현황'], head, ['고동현', '4', '205', '']], on, ['고동현'])!;
    expect(e.warnings.join(' ')).toContain('3번째 줄: 보강수업선생님 칸이 비어 있어 건너뜁니다.');
    const w = parseCover([['정형욱T 12월 24일 보강수업 현황'], head, ['고동현', '4', '205', '류학철']], on, ['정형욱', '고동현', '류학철'])!;
    expect(covers(w).map((c) => c[5])).toEqual(['고동현']);
  });

  it('제목 날짜 읽기', () => {
    expect(dateFromTitle('12월 24일 보강수업 현황', on)).toBe('2026-12-24');
    expect(dateFromTitle('12.24(목) 보강수업 현황', on)).toBe('2026-12-24');
    expect(dateFromTitle('2027년 1월 5일 보강', on)).toBe('2027-01-05');
    expect(dateFromTitle('임다상T 보강수업 현황', on)).toBe('');
    expect(absentFromTitle('고동현T 12월 24일 보강수업 현황')).toBe('고동현');
    expect(absentFromTitle('12월 24일 보강수업 현황')).toBe('');
  });
});

describe('보강수업 현황 점검(DUT-1·2·3·8·9)', () => {
  const on = new Date(2026, 11, 24, 10);
  const names = ['가나다', '라마바', '김영수(국어)', '김영수(수학)', '보강일', '보강이'];
  const base = { rows: names.map((name) => ({ name, slots: [] })) } as unknown as Parameters<typeof parseChangeWorkbook>[1];
  const head = ['', '교시', '학반', '보강수업선생님'];
  const T = '12월 24일 보강수업 현황';
  type Rows = (string | number | null)[][];
  const read = (...sheets: { name: string; rows: Rows; hidden?: boolean }[]): ReturnType<typeof parseChangeWorkbook> => parseChangeWorkbook(sheets, base, on);
  const one = (rows: Rows): ReturnType<typeof parseChangeWorkbook> => read({ name: 'Sheet1', rows });
  const covers = (r: { changes: { kind: string; date: string; period: number; other?: string; teacher: string }[] }): unknown[] =>
    r.changes.filter((c) => c.kind === 'cover').map((c) => [c.date.slice(5), c.period, c.other || '', c.teacher]);

  it('DUT-1 시간표에 없는 결강 선생님의 줄을 바로 위 선생님 수업으로 읽지 않는다', () => {
    const r = one([[T], [], head, ['가나다', '4', '205', '보강일'], ['', '6', '203', '보강이'], ['새로온', '2', '307', '보강일'], ['', '3', '308', '보강이'], ['라마바', '1', '101', '보강일']]);
    expect(covers(r)).toEqual([
      ['12-24', 4, '가나다', '보강일'],
      ['12-24', 6, '가나다', '보강이'],
      ['12-24', 2, '', '보강일'],
      ['12-24', 3, '', '보강이'],
      ['12-24', 1, '라마바', '보강일']
    ]);
    expect(r.changes.filter((c) => c.kind === 'out').map((c) => [c.teacher, c.period])).toEqual([['가나다', 4], ['가나다', 6], ['라마바', 1]]);
    expect(r.absent).toBe('가나다, 라마바');
    const w = r.warnings.join(' ');
    expect(w).toMatch(/6번째 줄: 표 맨 왼쪽 칸의 '새로온'은\(는\) 학기 시간표에 없는 이름/);
    expect(w).toContain('다른 선생님의 수업으로도 읽지 않음');
    expect(w).toContain('그 줄은 원래 선생님께 가는 안내가 빠집니다');
  });

  it("DUT-1 이름으로 읽지 못한 글('라마바 국어')도 바로 위 선생님 것이 아니고, 까닭·'〃'·요일은 이어 읽는다", () => {
    const r = one([[T], [], head, ['가나다', '4', '205', '보강일'], ['라마바 국어', '2', '307', '보강일'], ['', '3', '308', '보강이']]);
    expect(covers(r).map((c) => (c as unknown[])[2])).toEqual(['가나다', '', '']);
    expect(r.warnings.join(' ')).toContain("5번째 줄: 표 맨 왼쪽 칸의 '라마바 국어'에서 결강 선생님 이름을 읽지 못했습니다");
    const same = one([[T], [], head, ['가나다', '1', '205', '보강일'], ['(출장)', '2', '205', '보강일'], ['〃', '3', '205', '보강일'], ['목', '4', '205', '보강일']]);
    expect(covers(same).map((c) => (c as unknown[])[2])).toEqual(['가나다', '가나다', '가나다', '가나다']);
  });

  it('DUT-1 제목에 결강 선생님이 있으면 제목의 선생님, 왼쪽 칸에 다시 적으면 그 선생님으로 돌아온다', () => {
    const r = one([['가나다T 12월 24일 보강수업 현황'], [], head, ['', '1', '205', '보강일'], ['라마바', '2', '205', '보강일'], ['가나다', '3', '205', '보강일']]);
    expect(covers(r).map((c) => (c as unknown[])[2])).toEqual(['가나다', '라마바', '가나다']);
    // 예전 양식(날짜 칸)은 그대로
    const old = one([['가나다T 보강수업 현황'], [], ['날짜', '교시', '학반', '보강수업선생님'], ['12.24', '4', '205', '보강일'], ['(목)', '5', '205', '보강일'], ['12.28', '1', '101', '보강이']]);
    expect(covers(old)).toEqual([
      ['12-24', 4, '가나다', '보강일'],
      ['12-24', 5, '가나다', '보강일'],
      ['12-28', 1, '가나다', '보강이']
    ]);
    // 제목 선생님이 시간표에 없어도(새로 오신 분) 예전 양식은 제목대로
    expect(covers(one([['새로온T 보강수업 현황'], [], ['날짜', '교시', '학반', '보강수업선생님'], ['12.24', '4', '205', '보강일']]))).toEqual([['12-24', 4, '새로온', '보강일']]);
  });

  it('DUT-2 보강 시트가 여러 장이면 모두 읽고, 읽지 않은 시트는 이름을 알린다', () => {
    const s = (name: string, title: string, rows: Rows, hidden?: boolean): { name: string; rows: Rows; hidden?: boolean } => ({ name, rows: [[title], [], head, ...rows], hidden });
    const a = s('24일', T, [['가나다', '4', '205', '보강일']]);
    const b = s('28일', '12월 28일 보강수업 현황', [['라마바', '4', '205', '보강일']]);
    const r = read(a, b);
    expect(covers(r)).toEqual([
      ['12-24', 4, '가나다', '보강일'],
      ['12-28', 4, '라마바', '보강일']
    ]);
    expect(r.absent).toBe('가나다, 라마바');
    expect(r.warnings).toEqual(["보강 시트 2장('24일', '28일')을 함께 읽었습니다."]);
    // 시트를 쌓아 쓰는 파일: 지난 날 시트는 읽지 않고 알림(앞에 있어도)
    const past = read(s('21일', '12월 21일 보강수업 현황', [['라마바', '1', '101', '보강이']]), a);
    expect(covers(past)).toEqual([['12-24', 4, '가나다', '보강일']]);
    expect(past.warnings).toEqual(["'21일' 시트는 지난 날짜라 읽지 않았습니다."]);
    // 같은 수업을 다르게 적은 사본은 합치지 않고 알림, 똑같은 사본은 한 번만
    const copy = read(a, s('24일 고침', T, [['가나다', '4', '205', '보강이']]));
    expect(covers(copy)).toEqual([['12-24', 4, '가나다', '보강일']]);
    expect(copy.warnings.join(' ')).toContain("'24일 고침' 시트는 앞 시트와 같은 수업을 다르게 적어 읽지 않았습니다");
    expect(covers(read(a, { ...a, name: '사본' }))).toHaveLength(1);
    // 날짜를 안 고친 시트·숨긴 시트
    const bad = read(a, s('다음', '○월 ○일 보강수업 현황', [['라마바', '1', '101', '보강이']]));
    expect(bad.warnings.join(' ')).toContain("'다음' 시트는 읽지 못했습니다. 4번째 줄: 날짜를 알 수 없어 건너뜁니다.");
    expect(covers(read({ ...b, hidden: true }, a))).toEqual([['12-24', 4, '가나다', '보강일']]);
  });

  it("DUT-3 제목 날짜를 안 고쳤으면 '모양을 찾지 못했습니다'가 아니라 날짜를 적으라고 알린다", () => {
    for (const t of ['○월 ○일 보강수업 현황', '26.12.24 보강수업 현황']) {
      const r = one([[t], [], head, ['가나다', '4', '205', '보강일']]);
      expect(r.changes).toEqual([]);
      expect(r.warnings[0]).toContain("제목에 날짜를 '12월 24일 보강수업 현황'처럼 적어");
      expect(r.warnings.join(' ')).not.toContain('모양을 찾지 못했습니다');
    }
    expect(one([['○월 ○일 보강수업 현황'], [], head]).warnings.join(' ')).toContain('적힌 보강 수업이 없습니다');
    expect(one([['아무 표'], ['이름', '전화']]).warnings.join(' ')).toContain('모양을 찾지 못했습니다');
  });

  it('DUT-8 같은 이름 선생님의 괄호가 시간표에 있으면 떼지 않는다', () => {
    const r = one([[T], [], head, ['김영수(국어)', '4', '205', '보강일'], ['김영수 (수학) 선생님', '2', '307', '보강이'], ['가나다(출장)', '1', '101', '보강이']]);
    expect(covers(r).map((c) => (c as unknown[])[2])).toEqual(['김영수(국어)', '김영수(수학)', '가나다']);
    expect(absentFromTitle('김영수(국어)T 보강수업 현황', names)).toBe('김영수(국어)');
    expect(absentFromTitle('가나다(출장)T 보강수업 현황', names)).toBe('가나다');
    expect(covers(one([['김영수(국어)T 보강수업 현황'], [], ['날짜', ...head.slice(1)], ['12.24', '4', '205', '보강일']]))).toEqual([['12-24', 4, '김영수(국어)', '보강일']]);
  });

  it('DUT-9 머리줄 없이 제목만 다시 적은 둘째 표도 읽는다', () => {
    const rows: Rows = [[T], [], head, ['가나다', '4', '205', '보강일'], [], ['12월 28일 보강수업 현황'], ['라마바', '4', '205', '보강일'], ['', '5', '205', '보강이']];
    const want = [
      ['12-24', 4, '가나다', '보강일'],
      ['12-28', 4, '라마바', '보강일'],
      ['12-28', 5, '라마바', '보강이']
    ];
    expect(covers(one(rows))).toEqual(want);
    // 그 아래 머리줄을 갖춘 표가 또 있어도
    const more = one(rows.concat([[], ['12월 29일 보강수업 현황'], head, ['가나다', '1', '101', '보강일']]));
    expect(covers(more)).toEqual(want.concat([['12-29', 1, '가나다', '보강일']]));
  });

  describe('R2C-1 한 해 동안 시트를 쌓아 쓴 보강 엑셀', () => {
    const s = (name: string, title: string, rows: Rows): { name: string; rows: Rows } => ({ name, rows: [[title], [], head, ...rows] });
    const at = (d: Date, ...sheets: { name: string; rows: Rows }[]): ReturnType<typeof parseChangeWorkbook> => parseChangeWorkbook(sheets, base, d);
    const dates = (r: ReturnType<typeof parseChangeWorkbook>): string[] => changeDates(r.changes);
    const row = (absent: string, sub = '보강일'): Rows => [[absent, '4', '205', sub]];
    const dec = new Date(2026, 11, 26);

    it('봄 시트를 내년으로 읽지 않고 시트 이름과 날짜를 알린다', () => {
      const r = at(dec, s('3.5', '3월 5일 보강수업 현황', row('가나다')), s('5.12', '5월 12일 보강수업 현황', row('가나다')), s('10.7', '10월 7일 보강수업 현황', row('가나다')), s('12.28', '12월 28일 보강수업 현황', row('라마바')));
      expect(dates(r)).toEqual(['2026-12-28']);
      expect(r.absent).toBe('라마바');
      const w = r.warnings.join(' ');
      expect(w).toContain("'3.5' 시트의 3월 5일, '5.12' 시트의 5월 12일은(는) 지난 날짜인지 앞으로 올 날짜인지 알 수 없어 읽지 않았습니다");
      expect(w).toContain("'10.7' 시트는 지난 날짜라 읽지 않았습니다");
      expect(w).not.toContain('어린이날');
      // 9월에는 3월 초부터 내년이 된다
      expect(dates(at(new Date(2026, 8, 10), s('3.5', '3월 5일 보강수업 현황', row('가나다')), s('9.11', '9월 11일 보강수업 현황', row('라마바'))))).toEqual(['2026-09-11']);
      // 1월에 3월 시트(60일 안쪽)도, 새 학년도에 지난 가을 시트도
      expect(dates(at(new Date(2027, 0, 10), s('3.5', '3월 5일 보강수업 현황', row('가나다')), s('1.12', '1월 12일 보강수업 현황', row('라마바'))))).toEqual(['2027-01-12']);
      expect(dates(at(new Date(2027, 3, 12), s('10.20', '10월 20일 보강수업 현황', row('가나다')), s('4.13', '4월 13일 보강수업 현황', row('라마바'))))).toEqual(['2027-04-13']);
    });

    it('한 시트에 날짜 칸으로 쌓아 써도 그 날짜만 뺀다', () => {
      const old = at(dec, { name: '보강', rows: [['가나다T 보강수업 현황'], ['날짜', '교시', '학반', '보강수업선생님'], ['5.5', '1', '205', '보강일'], ['12.28', '1', '101', '보강이'], ['', '2', '101', '보강이']] });
      expect(covers(old)).toEqual([
        ['12-28', 1, '가나다', '보강이'],
        ['12-28', 2, '가나다', '보강이']
      ]);
      expect(old.warnings).toEqual([expect.stringContaining("'보강' 시트의 5월 5일은(는) 지난 날짜인지")]);
    });

    it('봄 시트만 있으면 읽지 않고 연도를 적게 하고, 연도가 있거나 2월에 올린 3월 보강은 읽는다', () => {
      const only = at(dec, s('3.5', '3월 5일 보강수업 현황', row('가나다')));
      expect(only.changes).toEqual([]);
      expect(only.warnings.join(' ')).toContain("'3.5' 시트의 3월 5일은(는)");
      expect(only.warnings.join(' ')).toContain('연도까지(예: 2026년 12월 24일) 적어');
      expect(dates(at(dec, s('3.5', '2027년 3월 5일 보강수업 현황', row('가나다')), s('12.28', '12월 28일 보강수업 현황', row('라마바'))))).toEqual(['2026-12-28', '2027-03-05']);
      expect(dates(at(new Date(2027, 1, 20), s('3.5', '3월 5일 보강수업 현황', row('가나다'))))).toEqual(['2027-03-05']);
      // 이번 학년도 안의 앞으로 올 날짜(방학 뒤 1월)는 그대로
      expect(dates(at(dec, s('12.28', '12월 28일 보강수업 현황', row('가나다')), s('1.7', '1월 7일 보강수업 현황', row('라마바'))))).toEqual(['2026-12-28', '2027-01-07']);
    });
  });

  it('R2C-4 표 가운데 날짜가 든 메모 줄은 제목이 아니다(앞 날짜·결강 선생님을 이어 쓴다)', () => {
    const want = [
      ['12-24', 4, '가나다', '보강일'],
      ['12-24', 6, '가나다', '보강이']
    ];
    ['(12/21 수업과 맞바꿈)', '※ 12/21 보강과 맞바꿈', '12월 21일 수업과 맞바꿈'].forEach((memo) => {
      expect(covers(one([[T], head, ['가나다', '4', '205', '보강일'], [memo], ['', '6', '206', '보강이']]))).toEqual(want);
      // 제목과 머리줄 사이에 있어도
      expect(covers(one([[T], [memo], head, ['가나다', '4', '205', '보강일'], ['', '6', '206', '보강이']]))).toEqual(want);
    });
    // 머리줄 없이 다시 적은 제목은 그대로 제목
    ['12월 28일 보강수업 현황', '(고침) 12월 28일 보강수업 현황', '12월 28일 보강수업', '12월 28일 수업 변경'].forEach((title) =>
      expect(covers(one([[T], head, ['가나다', '4', '205', '보강일'], [title], ['라마바', '6', '206', '보강이']]))).toEqual([want[0], ['12-28', 6, '라마바', '보강이']])
    );
  });
});
