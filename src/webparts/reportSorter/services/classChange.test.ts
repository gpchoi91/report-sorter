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
