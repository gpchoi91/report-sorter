/**
 * 수업 변경·시험 감독 안내(classChange) 오류 상황 회귀 테스트(1.61.0 점검에서 찾은 것).
 */
import { IChange, absentFromTitle, buildNotices, changeSources, knownCoverSlots, lineSource, planReminders, staleReminders, staleExamples, remindResultText, changeDates, dateLabel, mergeRemindFields, nearestDate, parseChangeWorkbook, parseClassSummary, parseCover, parseDiff, remindFields, reminderHtml, noticeHtml, parseRoomClass, sendConfirmText, todayTooLate, PRUNE_LATEST_TEXT } from './classChange';
import { examDate, examDayLabel, parseExamSheets, numberMap } from './examProctor';
import { toQueued, RemindQueue, isOtherReminder } from './remindQueue';
import { offDayOf, holidayTableCovers } from './holidays';
import { IScheduleGrid } from './schedule';
import { Graph } from './graph';

const today = new Date(2026, 11, 5); // 2026-12-05(토)
const cover = (rows: (string | number)[][]): (string | number)[][] => [['임다상T 보강수업 현황'], ['날짜', '교시', '학반', '과목', '보강수업선생님'], ...rows];

describe('수업 변경 오류 상황', () => {
  it('같은 시간 같은 선생님이 두 반 보강으로 겹치면 경고(막지는 않음)', () => {
    const r = parseCover(cover([['12.7', '2', '102', '국어', '김철수'], [null as unknown as string, '2', '105', '국어', '김철수']]), today)!;
    expect(r.warnings.join()).toMatch(/김철수 선생님이 12월 7일\(월\) 2교시에 두 곳/);
    expect(r.changes.filter((c) => c.kind === 'cover')).toHaveLength(2); // 막지 않고 경고만
  });

  it('같은 줄을 엑셀에 두 번 적어도 바뀐 수업은 한 번만 셈', () => {
    const row = ['12.7', '2', '102', '국어', '김철수'];
    const r = parseCover(cover([row, row]), today)!;
    expect(r.changes.filter((c) => c.kind === 'cover')).toHaveLength(1);
  });

  it('보강 선생님이 그 시간에 자기 수업이 있으면 경고(막지는 않음)', () => {
    const base: IScheduleGrid = {
      sheet: 't', title: '', kind: 'teacher', periods: 7,
      rows: [{ name: '김철수', slots: [{ day: 0, period: 2, text: '201 수학' }] }] // 월 2교시 수업 있음
    };
    const r = parseChangeWorkbook([{ name: '보강', rows: cover([['12.7', '2', '102', '국어', '김철수']]) }], base, today);
    expect(r.warnings.join()).toMatch(/김철수 선생님은 12월 7일\(월\) 2교시에 원래 수업\(201 수학\)/);
    expect(r.changes.length).toBeGreaterThan(0);
    // 그 시간이 비어 있으면 경고 없음
    const free = parseChangeWorkbook([{ name: '보강', rows: cover([['12.7', '3', '102', '국어', '김철수']]) }], base, today);
    expect(free.warnings.join()).not.toMatch(/원래 수업/);
  });

  it('엑셀 날짜 칸이 진짜 날짜("2026-12-07")·"2027.1.4"여도 읽음', () => {
    const r = parseCover(cover([['2026-12-07', '2', '102', '국어', '김철수']]), today)!;
    expect(r.changes[0].date).toBe('2026-12-07');
    expect(parseCover(cover([['2027.1.4', '2', '102', '국어', '김철수']]), today)!.changes[0].date).toBe('2027-01-04');
  });

  it('날짜 칸이 12.1(엑셀이 12.10을 숫자로 저장)이면 12월 1일로 읽고 확인 경고', () => {
    const r = parseCover(cover([[12.1, '2', '102', '국어', '김철수']]), today)!;
    // 12.10 을 입력했다면 12월 10일이어야 하지만 구분 불가 → 최소한 경고
    expect(r.changes[0].date).toBe('2026-12-01');
    expect(r.warnings.join()).toMatch(/'12\.1'은\(는\) 12월 1일\(화\)로 읽었습니다\. 12월 10일이면/);
    // 12.7처럼 헷갈리지 않는 날짜는 경고 없음
    expect(parseCover(cover([['12.7', '2', '102', '국어', '김철수']]), today)!.warnings).toEqual([]);
  });

  it('변경 날짜가 토요일·공휴일(12/25)이면 경고(막지는 않음)', () => {
    const r = parseCover(cover([['12.12', '2', '102', '국어', '김철수'], ['12.25', '3', '102', '국어', '김철수']]), today)!;
    expect(r.changes.map((c) => c.date)).toEqual(expect.arrayContaining(['2026-12-12', '2026-12-25']));
    expect(r.warnings.join()).toMatch(/12월 12일\(토\)은 토요일입니다/);
    expect(r.warnings.join()).toMatch(/12월 25일\(금\)은 성탄절입니다/);
  });

  it('제목이 "보강수업 현황"처럼 이름이 없으면 결강 선생님 없음 + 경고', () => {
    const rows = cover([['12.7', '2', '102', '국어', '김철수']]);
    rows[0] = ['보강수업 현황'];
    const r = parseCover(rows, today)!;
    expect(r.absent).toBeUndefined();
    expect(r.warnings.join()).toMatch(/결강 선생님 이름을 찾지 못했습니다/);
    expect(r.changes.filter((c) => c.kind === 'out')).toHaveLength(0);
  });

  it('제목 앞말("2학기")은 이름으로 보지 않음', () => {
    const rows = cover([['12.7', '2', '102', '국어', '김철수']]);
    rows[0] = ['2학기 보강수업 현황'];
    const r = parseCover(rows, today)!;
    expect(r.absent).toBeUndefined();
    rows[0] = ['2학기 임다상T 보강수업 현황'];
    expect(parseCover(rows, today)!.absent).toBe('임다상');
    rows[0] = ['김마상 선생님 보강수업 현황'];
    expect(parseCover(rows, today)!.absent).toBe('김마상');
  });

  it('교시 "3~4"·"6,7"은 교시마다 나눠 읽고, 못 읽는 교시는 경고', () => {
    const r = parseCover(cover([['12.7', '3~4', '102', '국어', '김철수'], ['12.7', '5', '102', '국어', '박영희'], ['12.7', '6,7', '102', '국어', '최수민']]), today)!;
    expect(r.changes.filter((c) => c.kind === 'cover').map((c) => [c.teacher, c.period])).toEqual([
      ['김철수', 3],
      ['김철수', 4],
      ['박영희', 5],
      ['최수민', 6],
      ['최수민', 7]
    ]);
    expect(r.warnings.join()).toMatch(/'3~4'를 3교시·4교시로 나눠 읽었습니다/);
    // 못 읽는 교시는 말없이 빠지지 않고 경고
    const bad = parseCover(cover([['12.7', '오후', '102', '국어', '김철수']]), today)!;
    expect(bad.warnings.join()).toMatch(/교시 '오후'를 읽지 못해 건너뜁니다/);
  });

  it('학반 "1-2"·"2-10"·"1학년 2반"도 읽고, 못 읽는 반은 경고', () => {
    expect(parseRoomClass('1-2')).toEqual({ grade: 1, cls: 2 });
    expect(parseRoomClass('2-10')).toEqual({ grade: 2, cls: 10 });
    expect(parseRoomClass('1학년 2반')).toEqual({ grade: 1, cls: 2 });
    const r = parseCover(cover([['12.7', '2', '강당', '국어', '김철수']]), today)!;
    expect(r.warnings.join()).toMatch(/반 '강당'을\(를\) 읽지 못해 담임 선생님 안내가 빠집니다/);
  });

  it('학반 "1110"(4자리)은 읽지 않음(3자리·1-10 꼴만)', () => {
    expect(parseRoomClass('110')).toEqual({ grade: 1, cls: 10 });
    expect(parseRoomClass('1110')).toBeUndefined();
  });

  it('주간 시간표: 12월 말~1월 초 걸친 주(월 28 … 금 1)는 해를 넘겨 올바른 날짜', () => {
    const base: IScheduleGrid = { sheet: 't', title: '', kind: 'teacher', periods: 1, rows: [{ name: '김라상', slots: [{ day: 4, period: 1, text: '105 국어' }] }] };
    const rows = [['김라상', '월(28)', '화(29)', '수(30)', '목(31)', '금(1)'], ['1교시', '', '', '', '', '']];
    const r = parseDiff(rows, base, new Date(2026, 11, 29))!;
    expect(r.changes.map((c) => c.date)).toEqual(['2027-01-01']);
  });

  it('주간 시간표: 학기 시간표에 없는(오타) 선생님은 경고', () => {
    const base: IScheduleGrid = { sheet: 't', title: '', kind: 'teacher', periods: 1, rows: [{ name: '김라상', slots: [] }] };
    const rows = [['김주운', '월(7)', '화(8)', '수(9)', '목(10)', '금(11)'], ['1교시', '105 국어', '', '', '', '']];
    const r = parseDiff(rows, base, today)!;
    expect(r.warnings.join()).toMatch(/김주운/);
  });

  it('주간 시간표: 같은 선생님 블록이 두 번 있어도 변경은 한 번', () => {
    const base: IScheduleGrid = { sheet: 't', title: '', kind: 'teacher', periods: 1, rows: [{ name: '김라상', slots: [] }] };
    const blk = [['김라상', '월(7)', '화(8)', '수(9)', '목(10)', '금(11)'], ['1교시', '105 국어', '', '', '', '']];
    const r = parseDiff([...blk, ...blk], base, today)!;
    expect(r.changes).toHaveLength(1);
  });

  it('동명이인 두 선생님이 같은 이름이면 안내 한 장으로 합쳐짐(현재 동작 기록, 화면은 계정 2명이면 꺼 둠)', () => {
    // 엑셀에는 이름뿐이라 구분 불가 → buildNotices는 이름 하나로 묶음. UI는 계정 2명이면 끄고 확인 요구(ClassChangeView 128줄)
    const ns = buildNotices(
      [
        { date: '2026-12-07', period: 1, kind: 'cover', teacher: '김철수', grade: 1, cls: 1 },
        { date: '2026-12-07', period: 1, kind: 'cover', teacher: '김철수', grade: 2, cls: 3 }
      ],
      () => undefined
    );
    expect(ns).toHaveLength(1);
    expect(ns[0].byDate['2026-12-07']).toHaveLength(2); // 같은 시간 1교시가 두 줄 — 겹침 경고 없음
  });

  it('안내 HTML: 선생님 이름·머리말의 < > & 는 이스케이프', () => {
    const [n] = buildNotices([{ date: '2026-12-07', period: 1, kind: 'cover', teacher: '<b>김</b>', grade: 1, cls: 1 }], () => undefined);
    expect(noticeHtml(n, '안녕 {이름}', '', '앱')).not.toContain('<b>김</b>');
    expect(reminderHtml(n, '2026-12-07', '<i>', undefined)).not.toContain('<i>');
  });

  it('당일 알림 줄: 같은 엑셀을 두 번 올리면 제목·날짜가 똑같은 줄이 만들어짐', () => {
    const [n] = buildNotices([{ date: '2026-12-08', period: 1, kind: 'cover', teacher: '김철수', grade: 1, cls: 1 }], () => undefined);
    const a = remindFields(n, 'kim@x', '2026-12-08', '최');
    const b = remindFields(n, 'kim@x', '2026-12-08', '최');
    expect(a.Title).toBe(b.Title); // 중복 판별 가능한 키는 있음
  });

  it('예약 알림 목록에 같은 알림이 두 줄 있으면 두 번째 줄에 "같은 알림 또 있음" 표시(지울 수 있게 둘 다 보임)', () => {
    const f = (id: string, email = 'kim@x'): Parameters<typeof toQueued>[0][0] => ({ id, fields: { Title: '김철수 2026-12-08', NotifyDate: '2026-12-08', ToEmail: email, Message: '· 1교시', Sender: '최' } });
    const q = toQueued([f('1'), f('2', 'KIM@x')]);
    expect(q.map((x) => [x.id, !!x.dup])).toEqual([
      ['1', false],
      ['2', true]
    ]);
  });

  it('예약 알림 지우기: 이미 지워진 줄(404)은 지운 것으로 봄', async () => {
    const calls: string[] = [];
    const g = {
      getSiteId: async () => 's',
      getList: async () => ({ id: 'l', webUrl: 'u' }),
      call: async (m: string, p: string): Promise<unknown> => {
        calls.push(`${m} ${p}`);
        if (m === 'DELETE') throw Object.assign(new Error('itemNotFound'), { status: 404 });
        return { value: [] };
      }
    } as unknown as Graph;
    const q = new RemindQueue(g, { siteUrl: 'x' } as never);
    await expect(q.remove('9')).resolves.toBe('removed'); // 이미 없으면 성공으로 봐야 함(13회차: 결과를 돌려줌)
  });

  it('예약 알림 읽기: 목록이 없으면 빈 배열', async () => {
    const g = { getSiteId: async () => 's', getList: async () => undefined, call: async () => ({ value: [] }) } as unknown as Graph;
    expect(await new RemindQueue(g, { siteUrl: 'x' } as never).pending('2026-12-07')).toEqual([]);
  });

  it('실패(SendError)한 알림은 실패 표시, 3번 실패해 멈춘(보냄=예) 알림도 안 간 것으로 보임', () => {
    const it = { id: '1', fields: { Title: '김철수 2026-12-08', NotifyDate: '2026-12-08', ToEmail: 'kim@x', Message: '· 1교시', SendError: '채팅 못 만듦', Tries: 2 } };
    const q = toQueued([it]);
    expect([q[0].failed, q[0].tries, q[0].gaveUp]).toEqual(['채팅 못 만듦', 2, undefined]);
    const stop = toQueued([{ id: '2', fields: { ...it.fields, Sent: true, Tries: 3 } }]);
    expect(stop[0].gaveUp).toBe(true);
    // 잘 보낸 것은 여전히 빠짐
    expect(toQueued([{ id: '3', fields: { Title: '김철수 2026-12-08', NotifyDate: '2026-12-08', Sent: true } }])).toEqual([]);
  });

  it('지난 날인데 안 간 알림은 missed 표시(조용히 사라지지 않음)', () => {
    const f = (id: string, d: string): Parameters<typeof toQueued>[0][0] => ({ id, fields: { Title: `김철수 ${d}`, NotifyDate: d, ToEmail: 'kim@x' } });
    const q = toQueued([f('1', '2026-12-04'), f('2', '2026-12-08')], '2026-12-07');
    expect(q.map((x) => [x.id, !!x.missed])).toEqual([
      ['1', true],
      ['2', false]
    ]);
  });

  it('NotifyDate가 날짜+시각으로 와도 날짜만 쓰고 이름에 날짜가 붙지 않음', () => {
    const q = toQueued([{ id: '1', fields: { Title: '김철수 2026-12-10', NotifyDate: '2026-12-10T00:00:00Z', ToEmail: 'kim@x' } }]);
    expect([q[0].name, q[0].date]).toEqual(['김철수', '2026-12-10']);
  });

  it("다른 알림은 구분자 '|'까지 보고 뺌: '감독'으로 시작하는 이름은 수업 변경 알림으로 남음", () => {
    expect(isOtherReminder('감독|2026-12-10|a@x')).toBe(true);
    expect(isOtherReminder('감독채널|2026-12-10')).toBe(true);
    expect(isOtherReminder('당번|lunch|2026-12-07|1|지도 1')).toBe(true);
    expect(isOtherReminder('당번사본|lunch|2026-12-07|1|a@x')).toBe(true);
    expect(isOtherReminder('한눈에|a@x|2026-12-07')).toBe(true);
    const q = toQueued([{ id: '1', fields: { Title: '감독관 2026-12-10', NotifyDate: '2026-12-10', ToEmail: 'k@x' } }]);
    expect(q.map((x) => x.name)).toEqual(['감독관']);
  });

  it('예약 알림 읽기: 지난 날짜 범위를 주면 그 날부터 읽고 missed 표시', async () => {
    const urls: string[] = [];
    const g = {
      getSiteId: async () => 's',
      getList: async () => ({ id: 'l', webUrl: 'u' }),
      call: async (_m: string, p: string): Promise<unknown> => {
        urls.push(p);
        return { value: [{ id: '1', fields: { Title: '김 2026-11-30', NotifyDate: '2026-11-30', ToEmail: 'k@x' } }, { id: '2', fields: { Title: '김 2026-11-01', NotifyDate: '2026-11-01', ToEmail: 'k@x' } }] };
      }
    } as unknown as Graph;
    const q = await new RemindQueue(g, { siteUrl: 'x' } as never).pending('2026-12-07', 14);
    expect(urls[0]).toContain("ge '2026-11-23'");
    expect(q.map((x) => [x.id, x.missed])).toEqual([['1', true]]);
  });

  it('예약 알림 고치기: 같은 줄을 PATCH(새로 더하지 않음)', async () => {
    const calls: string[] = [];
    const g = {
      getSiteId: async () => 's',
      getList: async () => ({ id: 'l', webUrl: 'u' }),
      call: async (m: string, p: string): Promise<unknown> => {
        calls.push(`${m} ${p}`);
        return {};
      }
    } as unknown as Graph;
    await new RemindQueue(g, { siteUrl: 'x' } as never).update('7', { Message: 'x' });
    expect(calls).toEqual(['PATCH /sites/s/lists/l/items/7/fields']);
  });

  it('날짜 표기·가까운 해', () => {
    expect(dateLabel('2026-12-12')).toBe('12월 12일(토)');
    expect(nearestDate(1, 5, new Date(2026, 11, 31))).toBe('2027-01-05');
    expect(nearestDate(12, 28, new Date(2027, 0, 3))).toBe('2026-12-28');
    expect(changeDates([{ date: '2026-12-08', period: 1, kind: 'cover', teacher: 'a' }, { date: '2026-12-07', period: 1, kind: 'cover', teacher: 'a' }])).toEqual(['2026-12-07', '2026-12-08']);
  });

  it('공휴일 표: 2028년까지, 그 뒤 해는 "확인 못 함" 경고', () => {
    expect(offDayOf('2028-01-01')).toBeDefined();
    expect(offDayOf('2028-10-05')!.note).toMatch(/대체공휴일/);
    expect(holidayTableCovers('2028-06-01')).toBe(true);
    expect(holidayTableCovers('2029-03-05')).toBe(false);
    const r = parseCover(cover([['2029-03-05', '2', '102', '국어', '김철수']]), today)!;
    expect(r.warnings.join()).toMatch(/공휴일 표에 없는 해/);
  });
});

// ---------------------------------------------------------------- 시험 감독

const nums = [['번호', '이름'], ['1', '김철수'], ['2', '박영희'], ['3', '김철수'], ['4', '김 철수']];
const school = (rows: string[][], top = '2026학년도 2학기 기말고사 12월 10일'): string[][] => [[top], [], ['교시', '과목', '학년', '', '1반', '2반'], ...rows];

describe('시험 감독 배정표 오류 상황', () => {
  it('빈 엑셀: 사람 0명 + 경고(화면은 오류 메시지)', () => {
    const p = parseExamSheets([[]], [[]], { fallbackYear: 2026 });
    expect(p.people).toHaveLength(0);
    expect(p.warnings.length).toBeGreaterThan(0);
  });

  it('날짜 서식: "12월 10일"은 읽힘', () => {
    expect(examDate([['12월 10일']], 2026)).toBe('2026-12-10');
  });
  it('날짜 서식: 날짜 셀(2026-12-10)', () => {
    expect(examDate([['2026-12-10']], 2026)).toBe('2026-12-10');
  });
  it('날짜 서식: "12/10"', () => {
    expect(examDate([['12/10']], 2026)).toBe('2026-12-10');
  });
  it('날짜 서식: "2026.12.10."', () => {
    expect(examDate([['2026.12.10.']], 2026)).toBe('2026-12-10');
  });

  it('날짜를 못 읽으면 examDayLabel("")은 빈 글자', () => {
    expect(examDayLabel('')).toBe('');
    expect(examDayLabel('2026-12-10')).toBe('12/10(목)');
  });

  it('학년도 표의 1월 시험·연도 없는 1월 시험(가을 이후)은 다음 해', () => {
    // 12월(오늘) 화면에서 "1월 12일 … 시험"은 다음 해여야 함
    expect(examDate([['2026학년도 기말고사 1월 12일']], 2026)).toBe('2027-01-12');
    // 연도가 전혀 없으면: 지금이 9월 이후면 1·2월 시험은 다음 해
    expect(examDate([['기말고사 1월 12일']], 2026, 12)).toBe('2027-01-12');
    expect(examDate([['기말고사 1월 12일']], 2027, 1)).toBe('2027-01-12');
    // '2027년 1월'처럼 달력 연도면 그대로
    expect(examDate([['2027년 1월 12일 기말고사']], 2026)).toBe('2027-01-12');
  });

  it('2학기 표의 1~2월 날짜는 다음 해', () => {
    expect(examDate([['2026.2학기 기말 1월 8일']], 2026)).toBe('2027-01-08');
  });

  it('위쪽의 연도 아닌 20xx 숫자(예 2000)는 연도로 보지 않음', () => {
    expect(examDate([['문의 2000 내선', '12월 10일']], 2026)).toBe('2026-12-10');
  });

  it('동명이인: 넘버 시트에 같은 이름이 두 번호(1·3)면 한 사람으로 합쳐짐(현재 동작 기록, 화면은 명단에 같은 이름이 여럿이면 따로 표시)', () => {
    const p = parseExamSheets(school([['1', '국어', '1', '정', '1', '3']]), nums, { fallbackYear: 2026 });
    expect(p.people.filter((x) => x.name === '김철수')).toHaveLength(1);
    expect(p.people[0].duties).toHaveLength(2);
  });

  it('같은 선생님이 같은 교시에 두 반 감독이면 겹침 경고', () => {
    const p = parseExamSheets(school([['1', '국어', '1', '정', '1', '1']]), nums, { fallbackYear: 2026 });
    expect(p.people[0].duties).toHaveLength(2);
    expect(p.warnings).toEqual(['김철수 선생님 1교시 감독이 두 곳 이상에 겹칩니다. 엑셀의 감독 번호를 확인해 주세요.']);
  });

  it('넘버 시트에 없는 번호는 unknownNumbers', () => {
    const p = parseExamSheets(school([['1', '국어', '1', '정', '1', '9']]), nums, { fallbackYear: 2026 });
    expect(p.unknownNumbers).toEqual([9]);
  });

  it('이름 오타: 넘버 시트 이름이 명단과 달라도 그대로 사람으로 만들어짐(화면에서 계정 못 찾음으로 표시)', () => {
    const p = parseExamSheets(school([['1', '국어', '1', '정', '1', '']]), [['1', '김철스']], { fallbackYear: 2026 });
    expect(p.people.map((x) => x.name)).toEqual(['김철스']);
  });

  it('아래쪽 이름표 줄의 띄어 쓴 이름("이 영수")도 사람으로 읽음', () => {
    const rows = [...school([['1', '국어', '1', '정', '1', '2']]), [], ['운영진', '이 영수', '박영희']];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    const yh = p.people.find((x) => x.name === '박영희')!;
    expect(yh.duties.map((d) => d.text)).toContain('운영진');
    expect(yh.duties.map((d) => d.text)).not.toContain('이 영수');
    expect(p.people.find((x) => x.name === '이 영수')!.duties.map((d) => d.text)).toEqual(['운영진']);
  });

  it('아래쪽 영문 이름(John Kim)도 사람으로 읽음', () => {
    const rows = [...school([['1', '국어', '1', '정', '1', '2']]), [], ['운영진', 'John Kim']];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(p.people.map((x) => x.name)).toContain('John Kim');
  });

  it('병합 셀 흉내: 학년 칸이 병합되어 모든 칸에 같은 값이 와도 사람 수는 그대로', () => {
    const p = parseExamSheets(school([['1', '국어', '1', '정', '1', '2'], ['1', '국어', '1', '부', '2', '1']]), nums, { fallbackYear: 2026 });
    expect(p.people.map((x) => x.name).sort()).toEqual(['김철수', '박영희']);
  });

  it('numberMap: 번호 칸 오른쪽 이름만', () => {
    expect(numberMap(nums)[2]).toBe('박영희');
  });
});

describe('1회차 검토 반영(B팀)', () => {
  const n = (lines: string[], classes: number[] = [102]): Parameters<typeof mergeRemindFields>[0] => ({
    name: '김철수',
    roles: ['changed'],
    byDate: { '2026-12-10': lines },
    classes: { '2026-12-10': classes }
  });

  it('C2 같은 사람·같은 날 알림은 바꾸지 않고 없는 줄만 덧붙인다(다른 결강의 3교시가 남는다)', () => {
    const first = remindFields(n(['3교시 · 1학년 2반 · 임다상 선생님 수업 보강']), 'kim@x', '2026-12-10', '최', 'L');
    const q = toQueued([{ id: '1', fields: { Title: first.Title as string, NotifyDate: '2026-12-10', ToEmail: 'kim@x', Message: first.Message as string, Sender: '최' } }])[0];
    const m = mergeRemindFields(n(['5교시 · 1학년 5반 · 박하나 선생님 수업 보강'], [105]), 'kim@x', '2026-12-10', '이', q, 'L')!;
    const lines = toQueued([{ id: '1', fields: { Title: 'x 2026-12-10', NotifyDate: '2026-12-10', ToEmail: 'kim@x', Message: m.Message as string } }])[0].lines;
    expect(lines).toEqual(['3교시 · 1학년 2반 · 임다상 선생님 수업 보강', '5교시 · 1학년 5반 · 박하나 선생님 수업 보강']);
    expect(m.Message as string).toContain('1학년 2반·5반');
    expect(m.Sender).toBe('최·이');
  });

  it('C2 같은 엑셀을 다시 올리면(새 줄 없음) 고치지 않는다', () => {
    const notice = n(['3교시 · 1학년 2반 · 보강']);
    const f = remindFields(notice, 'kim@x', '2026-12-10', '최');
    const q = toQueued([{ id: '1', fields: { Title: 'x 2026-12-10', NotifyDate: '2026-12-10', ToEmail: 'kim@x', Message: f.Message as string, Sender: '최' } }])[0];
    expect(q.message).toBe(f.Message);
    expect(mergeRemindFields(notice, 'kim@x', '2026-12-10', '최', q)).toBeUndefined();
  });

  it('C2 parseClassSummary: 머리줄의 반 목록을 다시 읽는다', () => {
    expect(parseClassSummary('⏰ 오늘(12월 10일(목)) 1학년 2반·5반, 2학년 3반 수업 변경이 있습니다')).toEqual([102, 105, 203]);
    expect(parseClassSummary('⏰ 오늘 수업 수업 변경이 있습니다')).toEqual([]);
  });

  it('C2·D2 보내기 확인 문구: 첫 줄 = 하는 일(되돌릴 수 없음 포함), 참고는 • 줄로', () => {
    const t = sendConfirmText({ n: 3, attach: true, remindCount: 2, already: 1, todaySkipped: true });
    const lines = t.split('\n');
    expect(lines[0]).toContain('되돌릴 수 없습니다');
    expect(lines.slice(1).every((l) => l.indexOf('• ') === 0)).toBe(true);
    expect(lines.length).toBeLessThanOrEqual(5);
    expect(t).toContain('이미 걸린 알림 1건에 새 변경을 덧붙입니다');
    expect(sendConfirmText({ n: 0, attach: false, remindCount: 1, already: 0, todaySkipped: false })).toBe('당일 알림만 예약합니다.\n• 변경 당일 아침 7시 30분에 1명께 다시 알림이 갑니다.');
  });

  it('C18 7:20 판정은 넘긴 시각(보내기 누른 때) 기준', () => {
    expect(todayTooLate(new Date(2026, 11, 10, 7, 10))).toBe(false);
    expect(todayTooLate(new Date(2026, 11, 10, 7, 20))).toBe(true);
    expect(todayTooLate(new Date(2026, 11, 10, 7, 40))).toBe(true);
  });

  it('C12 날짜 칸의 날짜가 아닌 글((목)·〃)은 앞 날짜를 이어 쓰고 경고는 한 줄', () => {
    const r = parseCover(
      cover([
        ['12.7', '2', '102', '국어', '김철수'],
        ['(목)', '3', '103', '국어', '김철수'],
        ['〃', '4', '104', '국어', '김철수']
      ]),
      today
    )!;
    expect(r.changes.filter((c) => c.kind === 'cover').map((c) => c.date)).toEqual(['2026-12-07', '2026-12-07', '2026-12-07']);
    expect(r.warnings.filter((w) => w.indexOf('바로 위 날짜로 이어') >= 0).length).toBe(1);
    expect(r.warnings.some((w) => w.indexOf('날짜를 알 수 없어') >= 0)).toBe(false);
  });

  it('C13 결강 이름: 한글 5자·영문 이름도 읽는다', () => {
    expect(absentFromTitle('남궁민수아T 보강수업 현황')).toBe('남궁민수아');
    expect(absentFromTitle('John T 보강수업 현황')).toBe('John');
    expect(absentFromTitle('John Smith 선생님 보강수업 현황')).toBe('John Smith');
    expect(absentFromTitle('임다상T 보강수업 현황')).toBe('임다상');
    expect(absentFromTitle('보강수업 현황')).toBe('');
  });

  it('C6 공휴일: 2027 설(2/6~2/8)·대체 2/9, 2/10은 평일, 7/19 대체, 2028 설 1/26~28', () => {
    ['2027-02-06', '2027-02-07', '2027-02-08', '2027-02-09', '2027-07-19', '2027-08-16', '2027-10-04', '2027-10-11', '2027-12-27'].forEach((d) =>
      expect(offDayOf(d)).toBeDefined()
    );
    expect(offDayOf('2027-02-10')).toBeUndefined();
    ['2028-01-26', '2028-01-27', '2028-01-28', '2028-05-02', '2028-10-05', '2028-04-12'].forEach((d) => expect(offDayOf(d)).toBeDefined());
    expect(offDayOf('2028-01-25')).toBeUndefined();
    // 노동절: 2026년부터 공휴일(대통령령 제36290호), 2027년은 토요일이라 5/3이 대체공휴일
    ['2026-05-01', '2027-05-01', '2027-05-03', '2028-05-01'].forEach((d) => expect(offDayOf(d)).toMatchObject({ kind: 'holiday', note: expect.stringContaining('노동절') }));
    expect(offDayOf('2027-05-04')).toBeUndefined();
  });
});

describe('1회차 검토 반영(B팀): 시험 감독 연도', () => {
  it('C5 2학기·연도 없음: 1·2월에 올리면 1월 시험은 올해, 9~12월에 올리면 다음 해', () => {
    expect(examDate([['2학기 2차 지필 1월 6일']], 2027, 1)).toBe('2027-01-06');
    expect(examDate([['2학기 2차 지필 2월 3일']], 2027, 2)).toBe('2027-02-03');
    expect(examDate([['2학기 2차 지필 1월 6일']], 2026, 12)).toBe('2027-01-06');
    expect(examDate([['2학기 2차 지필 1월 6일']], 2026, 9)).toBe('2027-01-06');
    // 1월이 아닌 시험은 그대로 올해
    expect(examDate([['2학기 2차 지필 12월 10일']], 2026, 12)).toBe('2026-12-10');
  });
});

describe('2회차 검토 반영(B팀): 수업 변경 당일 알림 합치기', () => {
  const D = '2026-12-10';
  const hr = (g: number, c: number): string | undefined => (g === 1 && c === 2 ? '최담임' : undefined);
  const cov = (absent: string, sub: string, period: number, cls = 2): IChange[] => [
    { date: D, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls },
    { date: D, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls }
  ];
  const mail: { [name: string]: string } = { 김철수: 'kim@x', 박하나: 'park@x', 최담임: 'choi@x', 임다상: 'lim@x', 이수진: 'lee@x' };
  /** 알림을 거는 분(변경된 선생님·담임)만 */
  const items = (changes: IChange[]): { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[] =>
    buildNotices(changes, hr)
      .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate) }));
  /** 계획대로 목록에 쓴 뒤 다시 읽은 모양 */
  const queuedAfter = (changes: IChange[]): ReturnType<typeof toQueued> => {
    const plan = planReminders({ items: items(changes), queued: [], sources: changeSources(changes), sender: '최' });
    return toQueued(
      plan.add.map((a, i) => ({
        id: String(i + 1),
        fields: { Title: a.fields.Title as string, NotifyDate: a.date, ToEmail: a.email, Message: a.fields.Message as string, Sender: '최' }
      }))
    );
  };
  const linesOf = (fields: Record<string, unknown>): string[] =>
    toQueued([{ id: 'x', fields: { Title: 'x 2026-12-10', NotifyDate: D, ToEmail: 'a@x', Message: fields.Message as string } }])[0].lines;
  const plan = (changes: IChange[], queued: ReturnType<typeof toQueued>): ReturnType<typeof planReminders> =>
    planReminders({
      items: items(changes),
      queued,
      sources: changeSources(changes),
      sender: '최',
      prune: { dates: [D], protect: [] }
    });

  it('C1 lineSource: 줄 모양으로 결강 선생님(출처)을 읽는다', () => {
    expect(lineSource('3교시 · 1학년 2반 · 임다상 선생님 수업 보강', '김철수')).toBe('보강|임다상');
    expect(lineSource('3교시 · 1학년 2반 수업 → 김철수 선생님이 보강', '임다상')).toBe('보강|임다상');
    expect(lineSource('1학년 2반 3교시 · 임다상 선생님 → 김철수 선생님 보강', '최담임')).toBe('보강|임다상');
    expect(lineSource('1학년 2반 3교시 · 김철수 선생님 보강', '최담임')).toBeUndefined();
    expect(lineSource('3교시 · 1학년 2반 · 보강', '김철수')).toBeUndefined();
    expect(lineSource('3교시 · 105 국어 수업 빠짐', '김바상')).toBe('변경|김바상');
    expect(lineSource('3교시 · 105 국어 → 107 국어', '김바상')).toBe('변경|김바상');
    expect(lineSource('1학년 5반 3교시 · 김바상 선생님 국어 빠짐', '최담임')).toBe('변경|김바상');
    expect(changeSources(cov('임다상', '김철수', 3))).toEqual(['2026-12-10|보강|임다상']);
  });

  it('C1 고쳐서 다시 올리기: 같은 결강 선생님의 3교시 줄은 4교시로 바뀌고 옛 줄은 남지 않는다', () => {
    const q = queuedAfter(cov('임다상', '김철수', 3));
    const p = plan(cov('임다상', '김철수', 4), q);
    expect(p.add.length).toBe(0);
    expect(p.update.length).toBe(2); // 김철수 + 담임
    const kim = p.update.find((u) => u.email === 'kim@x')!;
    expect(linesOf(kim.fields)).toEqual(['4교시 · 1학년 2반 · 임다상 선생님 수업 보강']);
    const choi = p.update.find((u) => u.email === 'choi@x')!;
    expect(linesOf(choi.fields)).toEqual(['1학년 2반 4교시 · 임다상 선생님 → 김철수 선생님 보강']);
  });

  it('C1 보강 선생님이 바뀌면 빠진 선생님 알림은 지우고 새 선생님 알림을 건다', () => {
    const q = queuedAfter(cov('임다상', '김철수', 3));
    const p = plan(cov('임다상', '박하나', 3), q);
    expect(p.remove.map((x) => x.email)).toEqual(['kim@x']);
    expect(p.add.map((x) => x.email)).toEqual(['park@x']);
    expect(linesOf(p.update.find((u) => u.email === 'choi@x')!.fields)).toEqual(['1학년 2반 3교시 · 임다상 선생님 → 박하나 선생님 보강']);
    // 끈 분(protect)의 알림은 건드리지 않는다
    const kept = planReminders({ items: items(cov('임다상', '박하나', 3)), queued: q, sources: ['2026-12-10|보강|임다상'], sender: '최', prune: { dates: [D], protect: ['KIM@x'] } });
    expect(kept.remove.length).toBe(0);
  });

  it('C1 다른 결강 건 줄은 그대로 두고 교시순으로 합친다', () => {
    const q = queuedAfter(cov('이수진', '김철수', 5));
    const p = plan(cov('임다상', '김철수', 3), q);
    const kim = p.update.find((u) => u.email === 'kim@x')!;
    expect(linesOf(kim.fields)).toEqual(['3교시 · 1학년 2반 · 임다상 선생님 수업 보강', '5교시 · 1학년 2반 · 이수진 선생님 수업 보강']);
    expect(p.remove.length).toBe(0);
  });

  it('C1·C13 같은 엑셀을 다시 올리면 고치지 않고 "이미 같은 내용" N건', () => {
    const ch = cov('임다상', '김철수', 3);
    const p = plan(ch, queuedAfter(ch));
    expect(p.add.length + p.update.length + p.remove.length).toBe(0);
    expect(p.same).toBe(2);
    expect(remindResultText({ ok: 0, updated: 0, same: p.same })).toBe('이미 같은 내용으로 예약돼 있습니다 2건.');
    expect(remindResultText({ ok: 1, updated: 2, removed: 1 })).toBe('당일 알림 1건을 예약했습니다. 이미 걸린 알림 2건을 새 내용으로 고쳤습니다. 이번 엑셀에서 빠진 알림 1건을 지웠습니다.');
    expect(sendConfirmText({ n: 0, attach: false, remindCount: 2, already: 0, same: 2, todaySkipped: false })).toContain('이미 같은 내용으로 예약돼 있는 알림 2건은 그대로 둡니다');
  });

  it('C1(I) 흐름이 3번 실패해 멈춘 알림에는 합치지 않고 새로 건다', () => {
    const q = queuedAfter(cov('임다상', '김철수', 3)).map((x) => ({ ...x, gaveUp: true }));
    const p = plan(cov('임다상', '김철수', 4), q);
    expect(p.add.map((a) => a.email).sort()).toEqual(['choi@x', 'kim@x']);
    expect(p.update.length + p.remove.length).toBe(0);
  });

  it('C1 확인창: 첫 줄 + • 줄(첨부는 첫 줄에), 예전 줄을 바꾸면 끝에 가장 최근 판 줄 한 번', () => {
    const t = sendConfirmText({ n: 3, attach: true, remindCount: 2, already: 1, replaced: 2, stale: [{ name: '박하나', date: '2026-12-11' }], todaySkipped: true }).split('\n');
    expect(t.length).toBe(6);
    expect(t[5]).toBe(`• ${PRUNE_LATEST_TEXT}`);
    expect(t[0]).toContain('엑셀 파일 첨부');
    expect(t).toContain('• 예전 줄 2개를 새 내용으로 바꿉니다. 다른 변경 줄은 그대로 둡니다.');
  });

  it('C12 결강 이름: AI·ICT·SW처럼 전부 대문자 낱말은 이름이 아니다', () => {
    expect(absentFromTitle('AI 수업 보강 현황')).toBe('');
    expect(absentFromTitle('12월 ICT 수업 변경 현황')).toBe('');
    expect(absentFromTitle('SW 수업 시간 변경')).toBe('');
    expect(absentFromTitle('John T 보강수업 현황')).toBe('John');
    expect(absentFromTitle('Mary Ann Lee 선생님 보강수업 현황')).toBe('Mary Ann Lee');
    expect(absentFromTitle('AI 임다상T 보강수업 현황')).toBe('임다상');
  });
});

describe('3회차 검토 반영(B팀): 줄 출처 = (날짜, 종류, 출처 선생님)', () => {
  const D = '2026-12-10';
  const D2 = '2026-12-11';
  const hr = (g: number, c: number): string | undefined => (g === 1 && c === 2 ? '최담임' : g === 1 && c === 5 ? '오담임' : undefined);
  const mail: { [name: string]: string } = { 김철수: 'kim@x', 박하나: 'park@x', 최담임: 'choi@x', 오담임: 'oh@x', 임다상: 'lim@x', 이수진: 'lee@x' };
  const cov = (absent: string | undefined, sub: string, period: number, date = D, cls = 2): IChange[] => {
    const out: IChange[] = [{ date, period, kind: 'cover', teacher: sub, other: absent, grade: 1, cls }];
    if (absent) out.push({ date, period, kind: 'out', teacher: absent, other: sub, grade: 1, cls });
    return out;
  };
  const items = (changes: IChange[]): { notice: ReturnType<typeof buildNotices>[0]; email: string; dates: string[] }[] =>
    buildNotices(changes, hr)
      .filter((n) => n.roles.indexOf('changed') >= 0 || n.roles.indexOf('homeroom') >= 0)
      .map((n) => ({ notice: n, email: mail[n.name], dates: Object.keys(n.byDate) }));
  /** 계획대로 목록에 쓴 뒤 다시 읽은 모양(여러 엑셀을 차례로) */
  const queuedAfter = (...sets: IChange[][]): ReturnType<typeof toQueued> => {
    let q: ReturnType<typeof toQueued> = [];
    let id = 1;
    sets.forEach((changes) => {
      const p = planReminders({ items: items(changes), queued: q, sources: changeSources(changes), sender: '최' });
      const raw = q.map((x) => {
        const u = p.update.find((y) => y.id === x.id);
        return { id: x.id, fields: { Title: `${x.name} ${x.date}`, NotifyDate: x.date, ToEmail: x.email, Message: (u ? u.fields.Message : x.message) as string, Sender: '최' } };
      });
      p.add.forEach((a) => raw.push({ id: String(id++ + 100), fields: { Title: a.fields.Title as string, NotifyDate: a.date, ToEmail: a.email, Message: a.fields.Message as string, Sender: '최' } }));
      q = toQueued(raw);
    });
    return q;
  };
  const linesOf = (fields: Record<string, unknown>): string[] =>
    toQueued([{ id: 'x', fields: { Title: 'x 2026-12-10', NotifyDate: D, ToEmail: 'a@x', Message: fields.Message as string } }])[0].lines;
  const plan = (changes: IChange[], queued: ReturnType<typeof toQueued>, quiet?: string[]): ReturnType<typeof planReminders> =>
    planReminders({ items: items(changes), queued, sources: changeSources(changes), sender: '최', prune: { dates: changeDates(changes), protect: [] }, quiet });

  it('R2C-2 결강 이름을 모르는 채 보낸 뒤 고쳐 다시 올리면 같은 수업의 옛 보강 줄은 새 줄로 바뀐다', () => {
    const one = (other: string | undefined, sub: string, period: number, cls = 2): IChange[] => [
      { date: D, period, kind: 'cover', teacher: sub, grade: 1, cls, other },
      ...(other ? [{ date: D, period, kind: 'out' as const, teacher: other, grade: 1, cls, other: sub }] : [])
    ];
    const again = (changes: IChange[], q: ReturnType<typeof toQueued>): ReturnType<typeof planReminders> =>
      planReminders({ items: items(changes), queued: q, sources: changeSources(changes), slots: knownCoverSlots(changes), sender: '최', prune: { dates: changeDates(changes), protect: [] } });
    const at = (email: string, p: ReturnType<typeof planReminders>): string[] => linesOf(p.update.filter((u) => u.email === email)[0].fields);
    const q = queuedAfter(one(undefined, '김철수', 6));
    // ① 이름만 고침: 같은 수업이 두 줄로 나오지 않음(빠진 수업으로 알리지도 않음)
    const same = again(one('박하나', '김철수', 6), q);
    expect(at(mail.김철수, same)).toEqual(['6교시 · 1학년 2반 · 박하나 선생님 수업 보강']);
    expect(at(mail.최담임, same)).toEqual(['1학년 2반 6교시 · 박하나 선생님 → 김철수 선생님 보강']);
    expect(same.update.every((u) => !u.dropped)).toBe(true);
    // ② 보강 선생님도 바뀜: 빠진 분의 알림은 지우고 담임께는 새 줄만
    const moved = again(one('박하나', '이수진', 6), q);
    expect(moved.remove.map((x) => x.email)).toEqual([mail.김철수]);
    expect(at(mail.최담임, moved)).toEqual(['1학년 2반 6교시 · 박하나 선생님 → 이수진 선생님 보강']);
    // 빠진 분이 다른 보강을 받으면 그 알림에서 빠진 것을 알린다
    const more = again([...one('박하나', '이수진', 6), ...one('박하나', '김철수', 2)], q);
    expect(at(mail.김철수, more)).toEqual(['2교시 · 1학년 2반 · 박하나 선생님 수업 보강']);
    expect(more.update.filter((u) => u.email === mail.김철수)[0].dropped).toBe('more');
    // 다른 반·다른 교시나, 이번에도 결강을 모르면 예전처럼 그대로 둔다
    expect(again(one('박하나', '이수진', 5), q).remove).toEqual([]);
    expect(again(one('박하나', '이수진', 6, 3), q).remove).toEqual([]);
    expect(again(one(undefined, '이수진', 6), q).remove).toEqual([]);
  });

  /** 박하나 선생님 시간표 수업변경: 3교시 105 국어 → 107 국어 */
  const diffPark: IChange[] = [{ date: D, period: 3, kind: 'swap', teacher: '박하나', before: '105 국어', after: '107 국어' }];

  it('I1 출처 키: 같은 선생님이라도 수업변경 줄과 보강 줄은 다른 출처', () => {
    expect(changeSources(diffPark)).toEqual([`${D}|변경|박하나`]);
    expect(changeSources(cov('박하나', '김철수', 4))).toEqual([`${D}|보강|박하나`]);
    expect(changeSources(cov(undefined, '김철수', 4))).toEqual([]);
  });

  it('I1 박 선생님 수업변경 줄이 걸린 뒤 박 선생님 결강 보강 엑셀을 올려도 수업변경 줄은 남는다', () => {
    const q = queuedAfter(diffPark);
    const parkQ = q.find((x) => x.email === 'park@x')!;
    expect(parkQ.lines).toEqual(['3교시 · 105 국어 → 107 국어']);
    const p = plan(cov('박하나', '김철수', 4), q);
    // 박하나 본인 알림은 걸지 않음(원래 선생님) → prune도 '보강|박하나' 줄만 보므로 그대로
    expect(p.remove.length).toBe(0);
    expect(p.update.find((u) => u.email === 'park@x')).toBeUndefined();
    expect(p.replaced).toBe(0);
    // 반대 방향: 보강 줄이 걸린 뒤 수업변경 엑셀
    const q2 = queuedAfter(cov('임다상', '박하나', 2));
    const p2 = plan(diffPark, q2);
    const park = p2.update.find((u) => u.email === 'park@x')!;
    expect(linesOf(park.fields)).toEqual(['2교시 · 1학년 2반 · 임다상 선생님 수업 보강', '3교시 · 105 국어 → 107 국어']);
    expect(p2.replaced).toBe(0);
  });

  it('C7 같은 결강 선생님·같은 날을 오전·오후 엑셀로 나눠 올리면 앞 줄이 바뀌고 확인창에 개수가 나온다', () => {
    const q = queuedAfter(cov('임다상', '김철수', 2));
    const p = plan(cov('임다상', '김철수', 6), q);
    expect(linesOf(p.update.find((u) => u.email === 'kim@x')!.fields)).toEqual(['6교시 · 1학년 2반 · 임다상 선생님 수업 보강']);
    expect(p.replaced).toBe(2); // 김철수 1줄 + 담임 1줄
    const t = sendConfirmText({ n: 2, attach: false, remindCount: 2, already: p.update.length + p.remove.length, replaced: p.replaced, todaySkipped: false });
    expect(t).toContain('• 예전 줄 2개를 새 내용으로 바꿉니다.');
  });

  it('I1 다른 날짜 줄은 같은 결강 선생님이라도 그대로 둔다', () => {
    // 12/11에 임다상 결강 줄이 이미 걸려 있음
    const q = queuedAfter(cov('임다상', '김철수', 3, D2));
    // 이번 엑셀: 12/10 임다상 결강 + 12/11 이수진 결강(같은 김철수 선생님이 보강)
    const ch = cov('임다상', '김철수', 2, D).concat(cov('이수진', '김철수', 5, D2));
    const p = plan(ch, q);
    const kim11 = p.update.find((u) => u.email === 'kim@x' && u.date === D2)!;
    expect(linesOf(kim11.fields)).toEqual(['3교시 · 1학년 2반 · 임다상 선생님 수업 보강', '5교시 · 1학년 2반 · 이수진 선생님 수업 보강']);
    expect(p.replaced).toBe(0);
    expect(p.remove.length).toBe(0);
  });

  it('I1 결강 선생님을 모르는 보강 엑셀은 바꾸지 않고 덧붙이기만(확인창도 덧붙입니다)', () => {
    const q = queuedAfter(cov(undefined, '김철수', 3));
    const p = plan(cov(undefined, '김철수', 4), q);
    expect(linesOf(p.update.find((u) => u.email === 'kim@x')!.fields)).toEqual(['3교시 · 1학년 2반 · 보강', '4교시 · 1학년 2반 · 보강']);
    expect(p.replaced).toBe(0);
    const t = sendConfirmText({ n: 1, attach: false, remindCount: 1, already: 2, appendOnly: true, todaySkipped: false });
    expect(t).toContain('덧붙입니다');
    expect(t).not.toContain('바꿉니다');
  });

  it('C2 이 엑셀에 없는 날의 예전 알림(앞뒤 14일 안)은 지우지 않고 알린다', () => {
    const q = queuedAfter(cov('임다상', '김철수', 3, D), cov('임다상', '박하나', 2, '2026-12-30'), cov('이수진', '김철수', 4, D2));
    // 고친 엑셀: 임다상 결강이 12/11만
    const ch = cov('임다상', '김철수', 3, D2);
    const st = staleReminders(q, ch);
    // 12/10(김철수·최담임)만. 12/30은 14일 밖, 12/11은 엑셀에 있는 날, 이수진 결강은 다른 출처
    expect(st.map((x) => `${x.date} ${x.name}`).sort()).toEqual([`${D} 김철수`, `${D} 최담임`]);
    expect(plan(ch, q).remove.filter((x) => x.date === D).length).toBe(0);
    const t = sendConfirmText({ n: 1, attach: false, remindCount: 1, already: 0, stale: st, todaySkipped: false });
    expect(t).toContain('• 이 엑셀에 없는 날 예전 알림 2건(12/10 ');
    expect(t).toContain('필요하면 예약 목록에서 지워 주세요');
    expect(staleExamples([1, 2, 3, 4].map((i) => ({ name: `가${i}`, date: D })))).toBe('12/10 가1, 12/10 가2, 12/10 가3 등');
  });

  it('C3 7:20 뒤 오늘 변경을 다시 올리면 보낸 오늘 항목은 내용만 고치고, 없으면 보냄 = 예로 적는다', () => {
    const first = queuedAfter(cov('임다상', '김철수', 3, D));
    // 흐름이 7:30에 보냄 → 보냄 = 예. keepSentOn으로 읽으면 sent 표시로 돌아온다
    const raw = first.map((x) => ({ id: x.id, fields: { Title: `${x.name} ${x.date}`, NotifyDate: x.date, ToEmail: x.email, Message: x.message as string, Sender: '최', Sent: true } }));
    expect(toQueued(raw, D).length).toBe(0);
    const q = toQueued(raw, D, D);
    expect(q.every((x) => x.sent)).toBe(true);
    const p = plan(cov('임다상', '박하나', 4, D), q, [D]);
    // 담임 항목은 내용만 고침(Sent 칸은 건드리지 않음)
    const choi = p.update.find((u) => u.email === 'choi@x')!;
    expect(linesOf(choi.fields)).toEqual(['1학년 2반 4교시 · 임다상 선생님 → 박하나 선생님 보강']);
    expect('Sent' in choi.fields).toBe(false);
    // 빠진 김철수 항목은 이미 갔으니 지우지도 고치지도 않고 직접 알릴 분으로 모음(보낸 기록을 남김), 새 박하나 항목은 보냄 = 예(다시 안 감)
    expect(p.remove.length).toBe(0);
    expect(p.update.find((u) => u.email === 'kim@x')).toBeUndefined();
    expect(p.sentPruned.map((x) => x.email)).toEqual(['kim@x']);
    expect(p.add.map((a) => [a.email, a.quiet, a.fields.Sent])).toEqual([['park@x', true, true]]);
    // quiet가 아닌 날에는 보낸 항목을 고치지 않는다
    expect(plan(cov('임다상', '박하나', 4, D), q).update.length).toBe(0);
    expect(remindResultText({ ok: 0, today: 2 })).toContain("오늘 한눈에 '바뀐 수업' 2건을 새 내용으로 맞췄습니다");
  });
});
