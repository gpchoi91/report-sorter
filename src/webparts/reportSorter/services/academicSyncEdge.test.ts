import {
  IExisting,
  ISyncBatch,
  ISyncItem,
  MARK_PROP,
  addDays,
  cleanLog,
  cleanName,
  createEvents,
  defaultSchoolYear,
  eventDays,
  eventPayload,
  excelToItems,
  gradeSuffix,
  hasTarget,
  looksLikeMail,
  neisToItems,
  normName,
  parseDay,
  parseRange,
  planRows,
  resolveTarget,
  schoolYearRange,
  syncError,
  targetBase,
  undoBatch,
  upsertBatch,
  yearOfMonth,
  loadExisting,
  listCalendars,
  ensureTestCalendar,
  TEST_CAL_NAME
} from './academicSync';
import { GraphError } from './graph';
import { setAppEnv } from './env';
import { TestGuard } from './testGuard';

const Y = 2027;
const neis = (ymd: string, name: string, sub = '해당없음', extra: { [k: string]: string } = {}): { [k: string]: string } => ({ AA_YMD: ymd, EVENT_NM: name, SBTR_DD_SC_NM: sub, ...extra });

describe('학사력: 날짜 읽기', () => {
  it('1 여러 날짜 모양', () => {
    expect(parseDay('2027-03-02', Y)).toBe('2027-03-02');
    expect(parseDay('2027.3.2.', Y)).toBe('2027-03-02');
    expect(parseDay('2027/3/2', Y)).toBe('2027-03-02');
    expect(parseDay('2027년 3월 2일(화)', Y)).toBe('2027-03-02');
    expect(parseDay('27.3.2', Y)).toBe('2027-03-02');
  });
  it('2 연도 없는 날짜는 학년도로(1·2월은 다음 해)', () => {
    expect(parseDay('3/2', Y)).toBe('2027-03-02');
    expect(parseDay('3월 2일', Y)).toBe('2027-03-02');
    expect(parseDay('1.5', Y)).toBe('2028-01-05');
    expect(parseDay('2월 14일', Y)).toBe('2028-02-14');
    expect(parseDay('12.31', Y)).toBe('2027-12-31');
  });
  it('3 엑셀 날짜 숫자', () => {
    expect(parseDay('46448', Y)).toBe('2027-03-02');
    expect(parseDay('100', Y)).toBeUndefined();
  });
  it('4 없는 날짜는 거른다', () => {
    expect(parseDay('2027-02-30', Y)).toBeUndefined();
    expect(parseDay('2/29', Y)).toBe('2028-02-29');
    expect(parseDay('2027-13-01', Y)).toBeUndefined();
    expect(parseDay('3/32', Y)).toBeUndefined();
  });
  it('5 글·빈칸', () => {
    expect(parseDay('', Y)).toBeUndefined();
    expect(parseDay('미정', Y)).toBeUndefined();
    expect(parseDay('추후 안내', Y)).toBeUndefined();
  });
  it('6 요일·시간 꼬리', () => {
    expect(parseDay('2027-03-02 09:00', Y)).toBe('2027-03-02');
    expect(parseDay('3월 2일 화요일', Y)).toBe('2027-03-02');
  });
  it('7 범위', () => {
    expect(parseRange('3.2~3.4', Y)).toEqual({ start: '2027-03-02', end: '2027-03-04' });
    expect(parseRange('3.2~4', Y)).toEqual({ start: '2027-03-02', end: '2027-03-04' });
    expect(parseRange('2027-03-30 ~ 2', Y)).toEqual({ start: '2027-03-30', end: '2027-04-02' });
    expect(parseRange('12.30~1.2', Y)).toEqual({ start: '2027-12-30', end: '2028-01-02' });
    expect(parseRange('2027-03-02 - 2027-03-05', Y)).toEqual({ start: '2027-03-02', end: '2027-03-05' });
  });
  it('8 범위 오류', () => {
    expect(parseRange('3.2~3.4~3.6', Y).error).toBeTruthy();
    expect(parseRange('미정~3.4', Y).error).toBeTruthy();
    expect(parseRange('3.2~언제', Y).error).toBeTruthy();
  });
  it('9 학년도', () => {
    expect(yearOfMonth(2027, 3)).toBe(2027);
    expect(yearOfMonth(2027, 2)).toBe(2028);
    expect(defaultSchoolYear(new Date(2026, 11, 10))).toBe(2027);
    expect(defaultSchoolYear(new Date(2027, 0, 10))).toBe(2027);
    expect(defaultSchoolYear(new Date(2027, 5, 10))).toBe(2027);
    expect(schoolYearRange(2027)).toEqual({ from: '2027-03-01', to: '2028-02-29' });
    expect(schoolYearRange(2026).to).toBe('2027-02-28');
    expect(addDays('2027-12-31', 1)).toBe('2028-01-01');
  });
});

describe('학사력: 이름', () => {
  it('10 줄바꿈·공백 정리, 너무 긴 이름 자르기', () => {
    expect(cleanName('  1학기\n중간고사\t ')).toBe('1학기 중간고사');
    expect(cleanName('가'.repeat(300)).length).toBe(200);
  });
  it('11 견주기 이름', () => {
    expect(normName('1학기 중간고사(1~3학년)')).toBe(normName('1학기중간고사 (1-3학년)'));
    expect(normName('Open Day')).toBe('openday');
  });
  it('12 메일 모양', () => {
    expect(looksLikeMail('calendar@school.kr')).toBe(true);
    expect(looksLikeMail('calendar')).toBe(false);
    expect(looksLikeMail('a @b.kr')).toBe(false);
  });
});

describe('학사력: NEIS', () => {
  it('13 토요휴업일은 뺀다', () => {
    expect(neisToItems([neis('20270306', '토요휴업일', '휴업일')])).toEqual([]);
  });
  it('14 공휴일·휴업일·행사 구분', () => {
    const r = neisToItems([neis('20270301', '삼일절', '공휴일'), neis('20270302', '입학식'), neis('20270505', '재량휴업일', '휴업일')]);
    expect(r.map((x) => x.kind)).toEqual(['holiday', 'event', 'off']);
  });
  it('15 이어지는 날은 하나로(주말 건너 이어짐 포함)', () => {
    const r = neisToItems(['20270726', '20270727', '20270728', '20270729', '20270730', '20270802', '20270803'].map((d) => neis(d, '여름방학', '휴업일')));
    expect(r).toHaveLength(1);
    expect(r[0]).toMatchObject({ start: '2027-07-26', end: '2027-08-03' });
  });
  it('16 평일이 비면 따로', () => {
    const r = neisToItems([neis('20270427', '중간고사'), neis('20270429', '중간고사')]);
    expect(r).toHaveLength(2);
  });
  it('17 공휴일을 건너 이어짐', () => {
    // 2027-05-05(수) 어린이날
    const r = neisToItems([neis('20270504', '체험학습'), neis('20270505', '어린이날', '공휴일'), neis('20270506', '체험학습')]);
    expect(r.find((x) => x.name === '체험학습')).toMatchObject({ start: '2027-05-04', end: '2027-05-06' });
  });
  it('18 같은 날 같은 줄 두 번은 하나', () => {
    expect(neisToItems([neis('20270302', '입학식'), neis('20270302', '입학식')])).toHaveLength(1);
  });
  it('19 날짜·이름이 이상한 줄은 버린다', () => {
    expect(neisToItems([neis('2027030', '입학식'), neis('20270230', '입학식'), neis('20270302', '  '), { EVENT_NM: 'x' }])).toEqual([]);
  });
  it('20 학년 표시', () => {
    expect(gradeSuffix({ ONE_GRADE_EVENT_YN: 'Y', TW_GRADE_EVENT_YN: 'N', THREE_GRADE_EVENT_YN: 'N' }, '모의고사')).toBe(' (1학년)');
    expect(gradeSuffix({ ONE_GRADE_EVENT_YN: 'Y', TW_GRADE_EVENT_YN: 'Y', THREE_GRADE_EVENT_YN: 'Y' }, '입학식')).toBe('');
    expect(gradeSuffix({ ONE_GRADE_EVENT_YN: '*', TW_GRADE_EVENT_YN: '*', THREE_GRADE_EVENT_YN: '*' }, '입학식')).toBe('');
    expect(gradeSuffix({ ONE_GRADE_EVENT_YN: 'Y', TW_GRADE_EVENT_YN: 'N', THREE_GRADE_EVENT_YN: 'N' }, '1학년 수련회')).toBe('');
    expect(gradeSuffix({}, '입학식')).toBe('');
  });
  it('21 학년이 다르면 같은 이름이어도 따로', () => {
    const r = neisToItems([
      neis('20270604', '모의고사', '해당없음', { ONE_GRADE_EVENT_YN: 'Y', TW_GRADE_EVENT_YN: 'N', THREE_GRADE_EVENT_YN: 'N' }),
      neis('20270604', '모의고사', '해당없음', { ONE_GRADE_EVENT_YN: 'N', TW_GRADE_EVENT_YN: 'N', THREE_GRADE_EVENT_YN: 'Y' })
    ]);
    expect(r.map((x) => x.name).sort()).toEqual(['모의고사 (1학년)', '모의고사 (3학년)']);
  });
  it('22 날짜순 정렬', () => {
    const r = neisToItems([neis('20270910', '나'), neis('20270302', '가')]);
    expect(r.map((x) => x.start)).toEqual(['2027-03-02', '2027-09-10']);
  });
});

describe('학사력: 엑셀', () => {
  const H = ['시작 날짜', '끝 날짜', '일정 이름', '대상'];
  it('23 머리글이 없으면 알림', () => {
    const r = excelToItems([['a', 'b'], ['1', '2']], Y);
    expect(r.items).toEqual([]);
    expect(r.errors[0].msg).toMatch(/머리글/);
  });
  it('24 기본 양식', () => {
    const r = excelToItems([H, ['2027-03-02', '', '입학식', ''], ['4/27', '4/30', '중간고사', ''], ['6.4', '', '모의고사', '3학년']], Y);
    expect(r.errors).toEqual([]);
    expect(r.items.map((i) => [i.start, i.end, i.name])).toEqual([
      ['2027-03-02', '2027-03-02', '입학식'],
      ['2027-04-27', '2027-04-30', '중간고사'],
      ['2027-06-04', '2027-06-04', '모의고사 (3학년)']
    ]);
  });
  it('25 제목 줄 아래 머리글', () => {
    const r = excelToItems([['2027학년도 학사일정'], [], ['날짜', '행사'], ['3/2', '입학식']], Y);
    expect(r.headerRow).toBe(3);
    expect(r.items).toHaveLength(1);
  });
  it('26 빈 줄은 조용히 넘어감', () => {
    const r = excelToItems([H, ['', '', '', ''], ['3/2', '', '입학식', '']], Y);
    expect(r.errors).toEqual([]);
    expect(r.items).toHaveLength(1);
  });
  it('27 이름 없는 줄', () => {
    expect(excelToItems([H, ['3/2', '', '', '']], Y).errors[0]).toMatchObject({ row: 2, msg: expect.stringMatching(/이름/) });
  });
  it('28 날짜 없는 줄', () => {
    expect(excelToItems([H, ['', '', '입학식', '']], Y).errors[0].msg).toMatch(/날짜가 비어/);
  });
  it('29 못 읽는 날짜', () => {
    expect(excelToItems([H, ['미정', '', '체육대회', '']], Y).errors[0].msg).toMatch(/미정/);
  });
  it('30 끝 날짜가 앞', () => {
    expect(excelToItems([H, ['2027-04-30', '2027-04-27', '시험', '']], Y).errors[0].msg).toMatch(/앞/);
  });
  it('31 너무 긴 일정', () => {
    expect(excelToItems([H, ['2027-03-02', '2027-12-31', '1학기', '']], Y).errors[0].msg).toMatch(/일이나/);
  });
  it('32 못 읽는 끝 날짜', () => {
    expect(excelToItems([H, ['3/2', '언젠가', '행사', '']], Y).errors[0].msg).toMatch(/끝 날짜/);
  });
  it('33 같은 줄 두 번', () => {
    const r = excelToItems([H, ['3/2', '', '입학식', ''], ['2027-03-02', '', '입학식', '']], Y);
    expect(r.items).toHaveLength(1);
    expect(r.dupes).toBe(1);
  });
  it('34 시작 칸에 범위', () => {
    expect(excelToItems([H, ['7/24~8/16', '', '여름방학', '']], Y).items[0]).toMatchObject({ start: '2027-07-24', end: '2027-08-16', kind: 'off' });
  });
  it('35 대상이 이미 이름에 있으면 붙이지 않음', () => {
    expect(excelToItems([H, ['3/2', '', '1학년 입학식', '1학년']], Y).items[0].name).toBe('1학년 입학식');
  });
  it('36 구분 칸으로 공휴일', () => {
    const r = excelToItems([['날짜', '일정', '구분'], ['3/1', '삼일절', '공휴일']], Y);
    expect(r.items[0].kind).toBe('holiday');
  });
  it('37 줄 번호는 엑셀 기준', () => {
    const r = excelToItems([['제목'], H, ['3/2', '', '입학식', '']], Y);
    expect(r.items[0].row).toBe(3);
  });
  it('38 줄이 짧아도(칸 모자람) 괜찮다', () => {
    expect(excelToItems([H, ['3/2', '', '입학식']], Y).items).toHaveLength(1);
  });
});

describe('학사력: 견주기', () => {
  const it1: ISyncItem = { start: '2027-03-02', end: '2027-03-02', name: '입학식', kind: 'event', source: 'neis' };
  it('39 같은 날 같은 이름 → 이미 있음, 안 고름', () => {
    const r = planRows([it1], [{ start: '2027-03-02', end: '2027-03-02', name: ' 입학식 ' }]);
    expect(r[0]).toMatchObject({ state: 'exists', pick: false });
  });
  it('40 비슷한 이름 → 비슷함, 안 고름', () => {
    const r = planRows([it1], [{ start: '2027-03-02', end: '2027-03-02', name: '2027학년도 입학식' }]);
    expect(r[0]).toMatchObject({ state: 'similar', pick: false, match: '2027학년도 입학식' });
  });
  it('41 다른 날 같은 이름 → 새 일정', () => {
    expect(planRows([it1], [{ start: '2027-03-03', end: '2027-03-03', name: '입학식' }])[0].state).toBe('new');
  });
  it('42 여러 날 일정 안에 같은 이름', () => {
    const r = planRows([{ ...it1, start: '2027-07-26', end: '2027-08-03', name: '여름방학' }], [{ start: '2027-07-24', end: '2027-08-16', name: '여름 방학' }]);
    expect(r[0].state).toBe('exists');
  });
  it('43 공휴일은 새 일정이어도 처음엔 안 고름', () => {
    expect(planRows([{ ...it1, kind: 'holiday', name: '삼일절' }], [])[0].pick).toBe(false);
  });
  it('44 한 글자 이름은 비슷함으로 보지 않음', () => {
    expect(planRows([it1], [{ start: '2027-03-02', end: '2027-03-02', name: '식' }])[0].state).toBe('new');
  });
  it('45 같은 항목 두 번 → 하나', () => {
    expect(planRows([it1, { ...it1 }], [])).toHaveLength(1);
  });
});

describe('학사력: Graph 일정 모양', () => {
  it('46 하루 종일 일정 끝은 다음 날 0시', () => {
    expect(eventPayload({ start: '2027-07-26', end: '2027-08-03', name: '방학', kind: 'off', source: 'neis' }, 'b1')).toMatchObject({
      isAllDay: true,
      start: { dateTime: '2027-07-26T00:00:00' },
      end: { dateTime: '2027-08-04T00:00:00' },
      isReminderOn: false,
      showAs: 'free',
      singleValueExtendedProperties: [{ id: MARK_PROP, value: 'b1' }]
    });
  });
  it('47 본문·참석자를 넣지 않는다(공개 일정)', () => {
    const p = eventPayload({ start: '2027-03-02', end: '2027-03-02', name: '입학식', kind: 'event', source: 'excel' }, 'b');
    expect(p.body).toBeUndefined();
    expect(p.attendees).toBeUndefined();
  });
  it('48 받은 일정 → 날짜', () => {
    expect(eventDays({ id: '1', subject: '방학', isAllDay: true, start: { dateTime: '2027-07-26T00:00:00.0000000' }, end: { dateTime: '2027-08-04T00:00:00.0000000' } })).toMatchObject({ start: '2027-07-26', end: '2027-08-03' });
    expect(eventDays({ id: '2', subject: '회의', start: { dateTime: '2027-03-02T15:00:00' }, end: { dateTime: '2027-03-02T16:00:00' } })).toMatchObject({ start: '2027-03-02', end: '2027-03-02' });
    expect(eventDays({ id: '3', subject: '취소', isCancelled: true, start: { dateTime: '2027-03-02T15:00:00' } })).toBeUndefined();
    expect(eventDays({ id: '4' })).toBeUndefined();
  });
  it('49 넣을 곳 주소', () => {
    expect(targetBase({ mailbox: ' Calendar@School.kr ' })).toBe('/users/calendar%40school.kr/calendar');
    expect(targetBase({ mailbox: 'c@s.kr', calendarId: 'AA/=' })).toBe('/users/c%40s.kr/calendars/AA%2F%3D');
    expect(hasTarget({ mailbox: ' ' })).toBe(false);
    expect(hasTarget(undefined)).toBe(false);
  });
});

describe('학사력: 기록', () => {
  const b = (id: string): ISyncBatch => ({ id, at: '2026-12-10T00:00:00Z', by: '가', source: 'neis', target: 't', base: '/me/calendars/x', events: [{ id: 'e', start: '2027-03-02', end: '2027-03-02', name: 'n' }] });
  it('50 묶음 넣기·바꾸기·최대 개수', () => {
    let log = upsertBatch(undefined, b('1'));
    log = upsertBatch(log, b('2'));
    log = upsertBatch(log, { ...b('1'), by: '나' });
    expect(log.batches.map((x) => x.id)).toEqual(['1', '2']);
    expect(log.batches[0].by).toBe('나');
    for (let i = 0; i < 40; i++) log = upsertBatch(log, b(`x${i}`));
    expect(log.batches).toHaveLength(30);
  });
  it('51 이상한 기록 파일은 빈 기록으로', () => {
    expect(cleanLog(undefined)).toEqual({ batches: [] });
    expect(cleanLog({ batches: 'x' })).toEqual({ batches: [] });
    expect(cleanLog({ batches: [null, { id: 1 }, { id: 'a', events: [null, { id: 'e' }] }] }).batches).toEqual([{ id: 'a', events: [{ id: 'e' }] }]);
  });
});

describe('학사력: 오류 문구', () => {
  it('52 권한 없음', () => {
    expect(syncError(new GraphError(403, 'Access is denied', 'ErrorAccessDenied'))).toMatch(/Calendars\.ReadWrite\.Shared/);
  });
  it('53 동의 필요', () => {
    expect(syncError(new Error('AADSTS65001: The user or administrator has not consented'))).toMatch(/관리자 동의/);
  });
  it('54 계정 없음', () => {
    expect(syncError(new GraphError(404, 'not found', 'ErrorInvalidUser'))).toMatch(/찾지 못했습니다/);
  });
  it('55 서버 바쁨·끊김·5xx', () => {
    expect(syncError(new GraphError(429, 'x'))).toMatch(/1~2분/);
    expect(syncError(new GraphError(0, 'x', 'network'))).toMatch(/인터넷/);
    expect(syncError(new GraphError(500, 'x'))).toMatch(/서버/);
  });
  it('56 창 닫음', () => {
    expect(syncError(new Error('user_cancelled'))).toMatch(/창이 닫혀/);
  });
  it('57 영어 원문만 있으면 감싼다', () => {
    expect(syncError(new GraphError(400, 'Bad thing'))).toMatch(/처리하지 못했습니다/);
  });
});

type Call = { m: string; p: string; body?: unknown; scopes?: string[] };
function fakeGraph(handler: (m: string, p: string, body?: unknown) => unknown): { call: <T>(m: string, p: string, body?: unknown, h?: unknown, scopes?: string[]) => Promise<T>; calls: Call[] } {
  const calls: Call[] = [];
  return {
    calls,
    call: async <T,>(m: string, p: string, body?: unknown, _h?: unknown, scopes?: string[]): Promise<T> => {
      calls.push({ m, p, body, scopes });
      const r = handler(m, p, body);
      if (r instanceof Error) throw r;
      return r as T;
    }
  };
}

const item = (d: string, name: string): ISyncItem => ({ start: d, end: d, name, kind: 'event', source: 'excel' });

describe('학사력: 넣기·되돌리기', () => {
  afterEach(() => setAppEnv('production'));
  const T = { base: '/users/c%40s.kr/calendar', label: 'c', test: false };

  it('58 넣기: 일부 실패해도 나머지는 넣는다', async () => {
    let n = 0;
    const g = fakeGraph((m, p, body) => ((body as { subject: string }).subject === '실패' ? new GraphError(400, 'bad') : { id: `id${++n}` }));
    const res = await createEvents(g, T, [item('2027-03-02', 'a'), item('2027-03-03', '실패'), item('2027-03-04', 'b')], 'B');
    expect(res.created).toHaveLength(2);
    expect(res.failed).toHaveLength(1);
    expect(g.calls.every((c) => c.p === `${T.base}/events` && c.scopes![0].indexOf('Shared') > 0)).toBe(true);
  });
  it('59 넣기: 권한 오류면 바로 멈춘다', async () => {
    const g = fakeGraph(() => new GraphError(403, 'denied', 'ErrorAccessDenied'));
    const items = Array.from({ length: 30 }, (_, i) => item(addDays('2027-03-02', i), `e${i}`));
    const res = await createEvents(g, T, items, 'B');
    expect(res.created).toHaveLength(0);
    expect(g.calls.length).toBeLessThanOrEqual(4);
    expect(res.skipped).toBeGreaterThan(20);
  });
  it('60 넣기: 멈추기', async () => {
    let n = 0;
    const g = fakeGraph(() => ({ id: `id${++n}` }));
    let stop = false;
    const res = await createEvents(g, T, Array.from({ length: 50 }, (_, i) => item(addDays('2027-03-02', i), `e${i}`)), 'B', {
      onProgress: (d) => {
        if (d >= 5) stop = true;
      },
      stop: () => stop
    });
    expect(res.created.length).toBeLessThan(50);
    expect(res.skipped).toBe(50 - res.created.length - res.failed.length);
  });
  it('61 넣기: 10개마다 기록 저장', async () => {
    let n = 0;
    const g = fakeGraph(() => ({ id: `id${++n}` }));
    const saved: number[] = [];
    await createEvents(g, T, Array.from({ length: 25 }, (_, i) => item(addDays('2027-03-02', i), `e${i}`)), 'B', {
      onChunk: async (c) => {
        saved.push(c.length);
      }
    });
    expect(saved.length).toBeGreaterThanOrEqual(2);
  });
  it('62 넣기: 기록 저장이 실패해도 넣기는 계속', async () => {
    let n = 0;
    const g = fakeGraph(() => ({ id: `id${++n}` }));
    const res = await createEvents(g, T, Array.from({ length: 12 }, (_, i) => item(addDays('2027-03-02', i), `e${i}`)), 'B', {
      onChunk: () => Promise.reject(new Error('save fail'))
    });
    expect(res.created).toHaveLength(12);
  });

  const batch: ISyncBatch = {
    id: 'B1',
    at: 'x',
    by: '가',
    source: 'neis',
    target: 't',
    base: '/users/c%40s.kr/calendar',
    events: [
      { id: 'keep', start: '2027-03-02', end: '2027-03-02', name: '입학식' },
      { id: 'del', start: '2027-03-03', end: '2027-03-03', name: '개학' },
      { id: 'gone', start: '2027-03-04', end: '2027-03-04', name: '행사' },
      { id: 'nomark', start: '2027-03-05', end: '2027-03-05', name: '회의' },
      { id: 'other', start: '2027-03-06', end: '2027-03-06', name: '다른 묶음' }
    ]
  };
  const ev = (id: string, subject: string, d: string, mark?: string): unknown => ({
    id,
    subject,
    isAllDay: true,
    start: { dateTime: `${d}T00:00:00` },
    end: { dateTime: `${addDays(d, 1)}T00:00:00` },
    singleValueExtendedProperties: mark ? [{ id: MARK_PROP, value: mark }] : []
  });

  it('63 되돌리기: 그대로인 것만 지우고 고친 것·표시 없는 것·다른 묶음은 남긴다', async () => {
    const g = fakeGraph((m, p) => {
      if (m === 'DELETE') return undefined;
      if (p.indexOf('/events/keep') >= 0) return ev('keep', '입학식(장소 변경)', '2027-03-02', 'B1');
      if (p.indexOf('/events/del') >= 0) return ev('del', '개학', '2027-03-03', 'B1');
      if (p.indexOf('/events/gone') >= 0) return new GraphError(404, 'x');
      if (p.indexOf('/events/nomark') >= 0) return ev('nomark', '회의', '2027-03-05');
      if (p.indexOf('/events/other') >= 0) return ev('other', '다른 묶음', '2027-03-06', 'B2');
      return new Error('?');
    });
    const r = await undoBatch(g, batch, ['s']);
    expect(r.deleted).toBe(1);
    expect(r.gone).toBe(1);
    expect(r.kept.map((k) => k.id).sort()).toEqual(['keep', 'nomark', 'other']);
    expect(g.calls.filter((c) => c.m === 'DELETE').map((c) => c.p)).toEqual(['/users/c%40s.kr/calendar/events/del']);
  });
  it('64 되돌리기: 날짜를 옮긴 일정은 남긴다', async () => {
    const g = fakeGraph((m) => (m === 'DELETE' ? undefined : ev('del', '개학', '2027-03-10', 'B1')));
    const r = await undoBatch(g, { ...batch, events: [batch.events[1]] }, ['s']);
    expect(r.kept).toHaveLength(1);
    expect(r.deleted).toBe(0);
  });
  it('65 되돌리기: 권한 오류면 멈추고 나머지를 실패로', async () => {
    const g = fakeGraph(() => new GraphError(403, 'denied'));
    const r = await undoBatch(g, batch, ['s']);
    expect(r.failed).toHaveLength(5);
    expect(g.calls).toHaveLength(1);
  });
  it('66 되돌리기: 일시 오류는 그 것만 실패', async () => {
    const g = fakeGraph((m, p) => (m === 'DELETE' ? undefined : p.indexOf('/events/del') >= 0 ? new GraphError(500, 'x') : new GraphError(404, 'x')));
    const r = await undoBatch(g, batch, ['s']);
    expect(r.failed).toHaveLength(1);
    expect(r.gone).toBe(4);
  });

  it('67 지금 일정 읽기: 다음 쪽까지, 취소된 것 빼기', async () => {
    const g = fakeGraph((m, p) =>
      p.indexOf('page2') >= 0
        ? { value: [ev('b', '나', '2027-03-03')] }
        : { value: [ev('a', '가', '2027-03-02'), { id: 'c', subject: '취소', isCancelled: true, start: { dateTime: '2027-03-02T00:00:00' } }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/page2' }
    );
    const r: IExisting[] = await loadExisting(g, T, '2027-03-01', '2027-03-31');
    expect(r.map((x) => x.name)).toEqual(['가', '나']);
    expect(g.calls[0].p).toMatch(/calendarView\?startDateTime=2027-03-01T00:00:00&endDateTime=2027-04-01T00:00:00/);
  });
  it('68 일정 목록 읽기는 Shared 권한으로', async () => {
    const g = fakeGraph(() => ({ value: [{ id: '1', name: '일정', isDefaultCalendar: true }, { name: 'id 없음' }] }));
    const r = await listCalendars(g, ' Calendar@S.kr ');
    expect(r).toHaveLength(1);
    expect(g.calls[0].p).toMatch(/^\/users\/calendar%40s\.kr\/calendars/);
    expect(g.calls[0].scopes![0]).toMatch(/Calendars\.ReadWrite\.Shared$/);
  });
  it('69 운영: 계정이 없으면 넣을 곳을 정하지 못한다', async () => {
    const g = fakeGraph(() => ({}));
    await expect(resolveTarget(g, undefined)).rejects.toThrow(/학사력 계정/);
    expect((await resolveTarget(g, { mailbox: 'c@s.kr', calendarName: '학사' })).label).toBe('c@s.kr › 학사');
  });
  it('70 테스트 주소: 실제 학사력 대신 내 학사력(테스트)', async () => {
    setAppEnv('test');
    const g = fakeGraph((m) => (m === 'GET' ? { value: [{ id: 'x', name: '다른 일정' }] } : { id: 'new1', name: TEST_CAL_NAME }));
    const t = await resolveTarget(g, { mailbox: 'calendar@s.kr' });
    expect(t).toMatchObject({ base: '/me/calendars/new1', test: true });
    expect(g.calls.some((c) => c.m === 'POST' && c.p === '/me/calendars')).toBe(true);
  });
  it('71 테스트 주소: 이미 있으면 다시 만들지 않는다', async () => {
    const g = fakeGraph(() => ({ value: [{ id: 'old', name: TEST_CAL_NAME }] }));
    expect((await ensureTestCalendar(g)).base).toBe('/me/calendars/old');
    expect(g.calls.every((c) => c.m === 'GET')).toBe(true);
  });
});

describe('학사력: 테스트 안전장치', () => {
  const guard = (): TestGuard =>
    new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me') === 0) return { id: 'me-id', mail: 'me@s.kr', userPrincipalName: 'me@s.kr' } as unknown as T;
      return {} as T;
    });
  it('72 (테스트) 이름의 내 일정만 만들 수 있다', async () => {
    const g = guard();
    expect((await g.check('POST', 'https://graph.microsoft.com/v1.0/me/calendars', { name: TEST_CAL_NAME })).kind).toBe('pass');
    await expect(g.check('POST', 'https://graph.microsoft.com/v1.0/me/calendars', { name: '학사력' })).rejects.toThrow(/테스트/);
  });
  it('73 실제 학사력 계정 일정에 쓰기·지우기는 막는다', async () => {
    const g = guard();
    await expect(g.check('POST', 'https://graph.microsoft.com/v1.0/users/calendar%40s.kr/calendar/events', { subject: 'x' })).rejects.toThrow();
    await expect(g.check('DELETE', 'https://graph.microsoft.com/v1.0/users/calendar%40s.kr/calendars/abc/events/1')).rejects.toThrow();
  });
  it('74 내 (테스트) 일정에 넣기는 통과', async () => {
    const r = await guard().check('POST', 'https://graph.microsoft.com/v1.0/me/calendars/abc/events', { subject: 'x' });
    expect(r.kind).toBe('pass');
  });
});
