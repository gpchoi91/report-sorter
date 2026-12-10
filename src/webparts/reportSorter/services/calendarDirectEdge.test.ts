import {
  DIRECT_CACHE_PREFIX,
  MARK_PROP,
  clearDirectCache,
  directKey,
  loadExisting,
  permanentCalFail,
  readSchoolCalendar,
  resetDirectBlock
} from './academicSync';
import { DIRECT_FAIL_MSG, FALLBACK_NOTE, ICalEvent, directCalendarKey, hasCalendar, loadCalendarEvents, setDirectCalendar } from './schoolCal';
import { GraphError } from './graph';
import { setAppEnv } from './env';

type Call = { m: string; p: string; scopes?: string[] & { silent?: boolean } };
function fakeGraph(handler: (m: string, p: string) => unknown): { call: <T>(m: string, p: string, b?: unknown, h?: unknown, s?: string[]) => Promise<T>; calls: Call[] } {
  const calls: Call[] = [];
  return {
    calls,
    call: async <T,>(m: string, p: string, _b?: unknown, _h?: unknown, scopes?: string[]): Promise<T> => {
      calls.push({ m, p, scopes: scopes as Call['scopes'] });
      const r = handler(m, p);
      if (r instanceof Error) throw r;
      return r as T;
    }
  };
}

const S = { mailbox: 'Calendar@School.kr', calendarName: '일정' };
const allDay = (id: string, subject: string, d: string, end?: string, extra: Record<string, unknown> = {}): unknown => ({
  id,
  subject,
  isAllDay: true,
  start: { dateTime: `${d}T00:00:00.0000000` },
  end: { dateTime: `${end || nextDay(d)}T00:00:00.0000000` },
  ...extra
});
function nextDay(d: string): string {
  const x = new Date(`${d}T00:00:00`);
  x.setDate(x.getDate() + 1);
  return `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}-${String(x.getDate()).padStart(2, '0')}`;
}
const ok = (v: unknown[]): ((m: string, p: string) => unknown) => () => ({ value: v });

beforeEach(() => {
  window.localStorage.clear();
  resetDirectBlock();
  setDirectCalendar('', undefined);
  setAppEnv('production');
});

describe('학사력 바로 읽기: Graph 호출', () => {
  it('1 학사력 계정 기본 일정의 calendarView를 읽는다', async () => {
    const g = fakeGraph(ok([allDay('a', '입학식', '2027-03-02')]));
    const r = await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    expect(r).toEqual([{ start: '2027-03-02', end: '2027-03-02', name: '입학식' }]);
    expect(g.calls[0].p.indexOf('/users/calendar%40school.kr/calendar/calendarView?')).toBe(0);
  });
  it('2 다른 일정(calendarId)이면 그 일정', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, { mailbox: 'c@s.kr', calendarId: 'AB=' }, '2027-03-01', '2027-03-07');
    expect(g.calls[0].p.indexOf('/users/c%40s.kr/calendars/AB%3D/calendarView?')).toBe(0);
  });
  it('3 동의 창 없이(silent) Calendars.ReadWrite.Shared', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    expect(g.calls[0].scopes![0]).toMatch(/Calendars\.ReadWrite\.Shared$/);
    expect(g.calls[0].scopes!.silent).toBe(true);
  });
  it('4 비공개·기밀 일정은 뺀다', async () => {
    const g = fakeGraph(ok([allDay('a', '공개', '2027-03-02', undefined, { sensitivity: 'normal' }), allDay('b', '개인', '2027-03-02', undefined, { sensitivity: 'private' }), allDay('c', '기밀', '2027-03-02', undefined, { sensitivity: 'confidential' })]));
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).map((e) => e.name)).toEqual(['공개']);
    expect(g.calls[0].p).toMatch(/sensitivity/);
  });
  it('5 취소된 일정·제목 없는 일정은 뺀다', async () => {
    const g = fakeGraph(ok([allDay('a', '취소', '2027-03-02', undefined, { isCancelled: true }), allDay('b', '', '2027-03-02'), allDay('c', '   ', '2027-03-03')]));
    expect(await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).toEqual([]);
  });
  it('6 여러 날 하루 종일 일정', async () => {
    const g = fakeGraph(ok([allDay('a', '여름방학', '2027-07-26', '2027-08-17')]));
    expect((await readSchoolCalendar(g, S, '2027-07-01', '2027-08-31'))[0]).toEqual({ start: '2027-07-26', end: '2027-08-16', name: '여름방학' });
  });
  it('7 시간 일정은 그날', async () => {
    const g = fakeGraph(ok([{ id: 't', subject: '협의회', start: { dateTime: '2027-03-03T15:00:00' }, end: { dateTime: '2027-03-03T16:00:00' } }]));
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07'))[0]).toMatchObject({ start: '2027-03-03', end: '2027-03-03' });
  });
  it('8 자정에 끝나는 시간 일정은 하루로', async () => {
    const g = fakeGraph(ok([{ id: 't', subject: '야간', start: { dateTime: '2027-03-03T20:00:00' }, end: { dateTime: '2027-03-04T00:00:00' } }]));
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07'))[0]).toMatchObject({ start: '2027-03-03', end: '2027-03-03' });
  });
  it('9 다음 쪽(@odata.nextLink)까지 읽는다', async () => {
    const g = fakeGraph((m, p) => (p.indexOf('page2') >= 0 ? { value: [allDay('b', '나', '2027-03-04')] } : { value: [allDay('a', '가', '2027-03-02')], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/page2' }));
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).map((e) => e.name)).toEqual(['가', '나']);
  });
  it('10 기간은 한국 시간(+09:00)으로, 끝 날 다음 날 0시까지', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    expect(decodeURIComponent(g.calls[0].p)).toMatch(/startDateTime=2027-03-01T00:00:00\+09:00&endDateTime=2027-03-08T00:00:00\+09:00/);
  });
  it('11 너무 많은 쪽이면 멈추고 알린다', async () => {
    const g = fakeGraph(() => ({ value: [], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/more' }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow(/너무 많아/);
  });
  it('12 학사력 계정이 없으면 읽지 않는다', async () => {
    const g = fakeGraph(ok([]));
    await expect(readSchoolCalendar(g, undefined, '2027-03-01', '2027-03-07')).rejects.toThrow(/정해지지/);
    await expect(readSchoolCalendar(g, { mailbox: ' ' }, '2027-03-01', '2027-03-07')).rejects.toThrow();
    expect(g.calls).toHaveLength(0);
  });
  it('13 읽기만 한다(쓰기 호출 없음)', async () => {
    const g = fakeGraph(ok([allDay('a', '가', '2027-03-02')]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    expect(g.calls.every((c) => c.m === 'GET')).toBe(true);
  });
  it('14 테스트 주소에서도 실제 학사력을 읽기만 한다', async () => {
    setAppEnv('test');
    const g = fakeGraph(ok([allDay('a', '가', '2027-03-02')]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    expect(g.calls[0].p.indexOf('/users/calendar%40school.kr/')).toBe(0);
    expect(g.calls.every((c) => c.m === 'GET')).toBe(true);
  });
});

describe('학사력 바로 읽기: 보관(캐시)', () => {
  const now = Date.parse('2027-03-02T09:00:00+09:00');
  it('15 15분 안에는 다시 읽지 않는다', async () => {
    const g = fakeGraph(ok([allDay('a', '가', '2027-03-02')]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now: now + 14 * 60000 });
    expect(g.calls).toHaveLength(1);
  });
  it('16 15분이 지나면 다시 읽는다', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now: now + 61 * 60000 });
    expect(g.calls).toHaveLength(2);
  });
  it('17 기기 시계가 거꾸로 가면 보관분을 믿지 않는다', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now: now - 5 * 60000 });
    expect(g.calls).toHaveLength(2);
  });
  it('18 기간이 다르면 따로 보관', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, S, '2027-03-08', '2027-03-14', { now });
    expect(g.calls).toHaveLength(2);
  });
  it('19 계정이 바뀌면 따로 보관', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, { mailbox: 'other@school.kr' }, '2027-03-01', '2027-03-07', { now });
    expect(g.calls).toHaveLength(2);
  });
  it('20 fresh(관리 › 바로 읽기 확인)는 보관분을 건너뛴다', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now, fresh: true });
    expect(g.calls).toHaveLength(2);
  });
  it('21 깨진 보관분은 무시하고 다시 읽는다', async () => {
    window.localStorage.setItem(`${DIRECT_CACHE_PREFIX}${directKey(S)}|2027-03-01|2027-03-07`, '{깨짐');
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    expect(g.calls).toHaveLength(1);
  });
  it('22 모양이 다른 보관분도 무시', async () => {
    window.localStorage.setItem(`${DIRECT_CACHE_PREFIX}${directKey(S)}|2027-03-01|2027-03-07`, JSON.stringify({ at: 'x', v: 'y' }));
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    expect(g.calls).toHaveLength(1);
  });
  it('23 학사력을 넣거나 되돌린 뒤 보관분 지우기', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    window.localStorage.setItem('rs.other', 'keep');
    clearDirectCache();
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    expect(g.calls).toHaveLength(2);
    expect(window.localStorage.getItem('rs.other')).toBe('keep');
  });
  it('24 저장 공간이 없어도 읽기는 된다', async () => {
    const orig = window.localStorage.setItem;
    window.localStorage.setItem = () => {
      throw new Error('QuotaExceeded');
    };
    try {
      const g = fakeGraph(ok([allDay('a', '가', '2027-03-02')]));
      expect(await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now })).toHaveLength(1);
    } finally {
      window.localStorage.setItem = orig;
    }
  });
  it('25 실패는 보관하지 않는다(일시 오류 뒤 바로 다시 읽음)', async () => {
    let n = 0;
    const g = fakeGraph(() => (++n === 1 ? new GraphError(503, 'busy') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now })).rejects.toThrow();
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    expect(g.calls).toHaveLength(2);
  });
});

describe('학사력 바로 읽기: 실패', () => {
  it('26 권한·공유 없음(403)은 잠시 다시 묻지 않는다', async () => {
    const g = fakeGraph(() => new GraphError(403, 'denied', 'ErrorAccessDenied'));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow(/공유하지 않았습니다/);
    await expect(readSchoolCalendar(g, S, '2027-03-08', '2027-03-14')).rejects.toThrow();
    expect(g.calls).toHaveLength(1);
  });
  it('27 공유 끊김(404)도 다시 묻지 않는다', async () => {
    const g = fakeGraph(() => new GraphError(404, 'x', 'ErrorItemNotFound'));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow(/공유/);
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
    expect(g.calls).toHaveLength(1);
  });
  it('28 동의가 없으면(silent 실패) 다시 묻지 않는다', async () => {
    const g = fakeGraph(() => new Error('InteractionRequiredAuthError: AADSTS65001: The user or administrator has not consented'));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow(/Calendars\.ReadWrite\.Shared/);
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
    expect(g.calls).toHaveLength(1);
  });
  it('29 일시 오류(429·503·끊김)는 다음에 다시 읽는다', async () => {
    for (const e of [new GraphError(429, 'x'), new GraphError(503, 'x'), new GraphError(0, 'x', 'network')]) {
      resetDirectBlock();
      window.localStorage.clear();
      let n = 0;
      const g = fakeGraph(() => (++n === 1 ? e : { value: [] }));
      await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
      await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).resolves.toEqual([]);
    }
  });
  it('30 다른 계정으로 바꾸면 실패 기억과 상관없이 읽는다', async () => {
    const g = fakeGraph((m, p) => (p.indexOf('calendar%40school.kr') >= 0 ? new GraphError(403, 'x') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
    await expect(readSchoolCalendar(g, { mailbox: 'new@school.kr' }, '2027-03-01', '2027-03-07')).resolves.toEqual([]);
  });
  it('31 fresh는 실패 기억을 무시하고 다시 묻고, 되면 기억을 지운다', async () => {
    let fail = true;
    const g = fakeGraph(() => (fail ? new GraphError(403, 'x') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
    fail = false;
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { fresh: true });
    await expect(readSchoolCalendar(g, S, '2027-03-08', '2027-03-14')).resolves.toEqual([]);
  });
  it('32 학사력을 넣은 뒤(보관분 지우기) 실패 기억도 지운다', async () => {
    let fail = true;
    const g = fakeGraph(() => (fail ? new GraphError(403, 'x') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
    fail = false;
    clearDirectCache();
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).resolves.toEqual([]);
  });
  it('33 다시 묻지 않을 실패 구분', () => {
    expect(permanentCalFail(new GraphError(401, 'x'))).toBe(false);
    expect(permanentCalFail(new GraphError(403, 'x'))).toBe(true);
    expect(permanentCalFail(new GraphError(404, 'x'))).toBe(true);
    expect(permanentCalFail(new Error('interaction_required'))).toBe(false);
    expect(permanentCalFail(new Error('login_required'))).toBe(false);
    expect(permanentCalFail(new Error('AADSTS65001 consent'))).toBe(true);
    expect(permanentCalFail(new GraphError(500, 'x'))).toBe(false);
    expect(permanentCalFail(new GraphError(429, 'x'))).toBe(false);
    expect(permanentCalFail(new Error('Failed to fetch'))).toBe(false);
  });
  it('34 이상한 응답(value 없음)은 빈 목록', async () => {
    const g = fakeGraph(() => ({}));
    expect(await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).toEqual([]);
  });
  it('35 시작이 없는 일정은 뺀다', async () => {
    const g = fakeGraph(ok([{ id: 'x', subject: '이상' }, null as unknown as object].filter((x) => x)));
    expect(await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).toEqual([]);
  });
});

describe('학사력 바로 읽기: 이번 주 학사일정 합치기', () => {
  const realFetch = (global as unknown as { fetch?: unknown }).fetch;
  const ics = (summary: string): string =>
    `BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nDTSTART;VALUE=DATE:20270302\r\nDTEND;VALUE=DATE:20270303\r\nSUMMARY:${summary}\r\nEND:VEVENT\r\nEND:VCALENDAR`;
  let fetched: string[] = [];
  beforeEach(() => {
    fetched = [];
    (global as unknown as { fetch: unknown }).fetch = async (u: string) => {
      fetched.push(u);
      if (u.indexOf('neis') >= 0) return { ok: true, status: 200, json: async () => ({ RESULT: { CODE: 'INFO-200' } }) };
      return { ok: true, status: 200, text: async () => ics('ICS 일정') };
    };
  });
  afterAll(() => {
    (global as unknown as { fetch: unknown }).fetch = realFetch;
  });
  const reader = (list: ICalEvent[] | Error): ((f: string, t: string) => Promise<ICalEvent[]>) => async () => {
    if (list instanceof Error) throw list;
    return list;
  };
  const ICS = { url: 'https://outlook.office365.com/owa/calendar/x/calendar.ics' };

  it('36 바로 읽기가 되면 ICS 주소는 읽지 않는다', async () => {
    setDirectCalendar('k', reader([{ start: '2027-03-02', end: '2027-03-02', name: '입학식' }]));
    const r = await loadCalendarEvents(undefined, ICS, '2027-03-01', '2027-03-07');
    expect(r.ev['2027-03-02'].name).toBe('입학식');
    expect(fetched).toHaveLength(0);
    expect(r.warn).toEqual([]);
    expect(r.directFailed).toBe(false);
  });
  it('37 바로 읽기가 안 되면 ICS 주소로', async () => {
    setDirectCalendar('k', reader(new Error('권한 없음')));
    const r = await loadCalendarEvents(undefined, ICS, '2027-03-01', '2027-03-07');
    expect(r.ev['2027-03-02'].name).toBe('ICS 일정');
    // 예비로 대신 보여 준다는 작은 안내, 아침 채팅은 평소처럼(calUnread 아님)
    expect(r.warn).toEqual([FALLBACK_NOTE]);
    expect(r.directFailed).toBe(true);
    expect(r.calUnread).toBe(false);
  });
  it('38 바로 읽기·ICS가 안 되면 학사력.json으로', async () => {
    setDirectCalendar('k', reader(new Error('권한 없음')));
    (global as unknown as { fetch: unknown }).fetch = async () => {
      throw new Error('CORS');
    };
    const r = await loadCalendarEvents(undefined, { ...ICS, file: '2026-12-01' }, '2027-03-01', '2027-03-07', async () => [{ start: '2027-03-02', end: '2027-03-02', name: '파일 일정' }]);
    expect(r.ev['2027-03-02'].name).toBe('파일 일정');
  });
  it('39 바로 읽기가 안 되고 예비도 없으면 까닭을 알린다', async () => {
    setDirectCalendar('k', reader(new Error('학사력 계정 일정을 바로 읽지 못했습니다. 권한')));
    const r = await loadCalendarEvents(undefined, undefined, '2027-03-01', '2027-03-07');
    expect(r.warn[0]).toBe(DIRECT_FAIL_MSG);
    expect(r.directFailed).toBe(true);
    expect(r.calUnread).toBe(true);
  });
  it('40 바로 읽기 없이 예전처럼 ICS', async () => {
    const r = await loadCalendarEvents(undefined, ICS, '2027-03-01', '2027-03-07');
    expect(r.ev['2027-03-02'].name).toBe('ICS 일정');
  });
  it('41 학사력 계정만 있어도 이번 주 학사일정이 보인다', () => {
    expect(hasCalendar(undefined, undefined)).toBe(false);
    setDirectCalendar('k', reader([]));
    expect(hasCalendar(undefined, undefined)).toBe(true);
  });
  it('42 등록 키(화면 다시 읽기용)', () => {
    expect(directCalendarKey()).toBe('');
    setDirectCalendar('c@s.kr|', reader([]));
    expect(directCalendarKey()).toBe('c@s.kr|');
    setDirectCalendar('', reader([]));
    expect(directCalendarKey()).toBe('');
    setDirectCalendar('x', undefined);
    expect(directCalendarKey()).toBe('');
  });
  it('43 기간 밖 일정은 뺀다', async () => {
    setDirectCalendar('k', reader([{ start: '2027-02-20', end: '2027-02-21', name: '밖' }, { start: '2027-02-27', end: '2027-03-03', name: '걸침' }]));
    const r = await loadCalendarEvents(undefined, undefined, '2027-03-01', '2027-03-07');
    expect(Object.keys(r.ev).sort()).toEqual(['2027-03-01', '2027-03-02', '2027-03-03']);
    expect(r.ev['2027-03-01'].name).toBe('걸침');
  });
  it('44 바로 읽은 일정과 NEIS의 같은 일정은 한 번만', async () => {
    (global as unknown as { fetch: unknown }).fetch = async () => ({
      ok: true,
      status: 200,
      json: async () => ({ SchoolSchedule: [{ head: [{ list_total_count: 1 }] }, { row: [{ AA_YMD: '20270302', EVENT_NM: '입학 식', SBTR_DD_SC_NM: '해당없음' }] }] })
    });
    setDirectCalendar('k', reader([{ start: '2027-03-02', end: '2027-03-02', name: '입학식' }]));
    const r = await loadCalendarEvents({ key: 'k' }, undefined, '2027-03-01', '2027-03-07');
    expect(r.ev['2027-03-02'].name.split(', ')).toHaveLength(1);
  });
  it('45 휴업일 표시(off)는 NEIS 것만', async () => {
    setDirectCalendar('k', reader([{ start: '2027-05-06', end: '2027-05-06', name: '재량휴업일' }]));
    const r = await loadCalendarEvents(undefined, undefined, '2027-05-01', '2027-05-07');
    expect(r.ev['2027-05-06'].off).toBe(false);
  });
  it('46 바로 읽기가 늦게 실패해도 NEIS 결과는 그대로', async () => {
    (global as unknown as { fetch: unknown }).fetch = async () => ({
      ok: true,
      status: 200,
      json: async () => ({ SchoolSchedule: [{ head: [{ list_total_count: 1 }] }, { row: [{ AA_YMD: '20270302', EVENT_NM: '입학식', SBTR_DD_SC_NM: '해당없음' }] }] })
    });
    setDirectCalendar('k', reader(new Error('x')));
    const r = await loadCalendarEvents({ key: 'k2' }, undefined, '2027-03-01', '2027-03-07');
    expect(r.ev['2027-03-02'].name).toBe('입학식');
  });
});

describe('학사력 바로 읽기: 견주기 읽기(넣기용)와 함께', () => {
  it('47 넣기용 읽기는 예전처럼(비공개도 견줌, 동의 창 허용)', async () => {
    const g = fakeGraph(ok([allDay('b', '개인', '2027-03-02', undefined, { sensitivity: 'private' })]));
    const r = await loadExisting(g, { base: '/users/c%40s.kr/calendar', label: '', test: false }, '2027-03-01', '2027-03-07');
    expect(r).toHaveLength(1);
    expect((g.calls[0].scopes as { silent?: boolean }).silent).toBeUndefined();
    expect(g.calls[0].p).not.toMatch(/sensitivity/);
  });
  it('48 계정 키는 대소문자·공백 무시', () => {
    expect(directKey({ mailbox: ' Calendar@School.KR ' })).toBe(directKey({ mailbox: 'calendar@school.kr' }));
    expect(directKey({ mailbox: 'c@s.kr', calendarId: 'x' })).not.toBe(directKey({ mailbox: 'c@s.kr' }));
    expect(directKey(undefined)).toBe('');
  });
  it('49 학사력 표시(확장 속성) 이름은 바뀌지 않는다(되돌리기 호환)', () => {
    expect(MARK_PROP).toMatch(/ReportSorterAcademicSync$/);
  });
  it('50 한 사람이 여러 화면(이번 주·당번·아침 채팅)에서 같은 기간을 읽으면 한 번만 부른다', async () => {
    const g = fakeGraph(ok([]));
    await Promise.all([readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')]);
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    expect(g.calls).toHaveLength(1);
  });
  it('51 일정 이름의 앞뒤 공백은 정리', async () => {
    const g = fakeGraph(ok([allDay('a', '  입학식  ', '2027-03-02')]));
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07'))[0].name).toBe('입학식');
  });
  it('52 오류 문구는 한국어로', async () => {
    const g = fakeGraph(() => new GraphError(400, 'Bad request'));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow(/처리하지 못했습니다/);
  });
});

describe('학사력 바로 읽기: 1차 검토 뒤 더한 상황', () => {
  const now = Date.parse('2027-03-02T09:00:00+09:00');
  beforeEach(() => {
    window.localStorage.clear();
    resetDirectBlock();
    setDirectCalendar('', undefined);
    setAppEnv('production');
  });
  it('53 여러 화면이 동시에 같은 기간을 부르면 Graph는 한 번', async () => {
    const g = fakeGraph(ok([allDay('a', '가', '2027-03-02')]));
    const r = await Promise.all([1, 2, 3].map(() => readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')));
    expect(g.calls).toHaveLength(1);
    expect(r[2]).toEqual(r[0]);
  });
  it('54 동시 읽기가 실패하면 다음에는 다시 읽는다(실패를 붙잡아 두지 않음)', async () => {
    let n = 0;
    const g = fakeGraph(() => (++n === 1 ? new GraphError(503, 'x') : { value: [] }));
    const r = await Promise.allSettled([1, 2].map(() => readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')));
    expect(r.every((x) => x.status === 'rejected')).toBe(true);
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).resolves.toEqual([]);
  });
  it('55 권한 실패 기억은 15분 뒤 풀린다(공유를 새로 받은 경우)', async () => {
    let fail = true;
    const g = fakeGraph(() => (fail ? new GraphError(403, 'x') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now })).rejects.toThrow();
    fail = false;
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now: now + 5 * 60000 })).rejects.toThrow();
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now: now + 16 * 60000 })).resolves.toEqual([]);
  });
  it('56 토큰 만료 직후 401은 다음에 바로 다시 읽는다', async () => {
    let n = 0;
    const g = fakeGraph(() => (++n === 1 ? new GraphError(401, 'x') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow();
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).resolves.toEqual([]);
  });
  it('57 로그인 만료(silent 실패)는 붙잡아 두지 않고 쉬운 문구', async () => {
    let n = 0;
    const g = fakeGraph(() => (++n === 1 ? new Error('InteractionRequiredAuthError: login_required') : { value: [] }));
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).rejects.toThrow(/다시 열어/);
    await expect(readSchoolCalendar(g, S, '2027-03-01', '2027-03-07')).resolves.toEqual([]);
  });
  it('58 같은 기기의 다른 선생님에게는 보관분을 주지 않는다', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { user: 'a@school.kr' });
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { user: 'B@school.kr' });
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { user: 'b@school.kr' });
    expect(g.calls).toHaveLength(2);
  });
  it('59 지난 보관분은 새로 쓸 때 지운다', async () => {
    const g = fakeGraph(ok([]));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07', { now });
    await readSchoolCalendar(g, S, '2027-03-08', '2027-03-14', { now: now + 20 * 60000 });
    const keys = Object.keys(window.localStorage).filter((k) => k.indexOf(DIRECT_CACHE_PREFIX) === 0);
    expect(keys).toHaveLength(1);
    expect(keys[0]).toMatch(/2027-03-08/);
  });
  it('60 바로 읽기 확인(fresh)이 되면 다른 기간 보관분도 새로 받는다', async () => {
    let name = '옛 이름';
    const g = fakeGraph(() => ({ value: [allDay('a', name, '2027-03-02')] }));
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    name = '새 이름';
    await readSchoolCalendar(g, S, '2027-03-01', '2027-03-31', { fresh: true });
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07'))[0].name).toBe('새 이름');
  });
  it('62 보관분을 지운 뒤 늦게 끝난 옛 읽기는 보관하지 않는다', async () => {
    let release: () => void = () => undefined;
    const gate = new Promise<void>((resolve) => (release = resolve));
    let name = '옛 이름';
    const g = {
      calls: [] as string[],
      call: async <T,>(_m: string, p: string): Promise<T> => {
        g.calls.push(p);
        const n = name;
        if (g.calls.length === 1) await gate;
        return { value: [allDay('a', n, '2027-03-02')] } as unknown as T;
      }
    };
    const slow = readSchoolCalendar(g, S, '2027-03-01', '2027-03-07');
    name = '새 이름';
    clearDirectCache();
    release();
    await slow;
    expect((await readSchoolCalendar(g, S, '2027-03-01', '2027-03-07'))[0].name).toBe('새 이름');
  });
  it('63 실패 문구: 401은 로그인 만료, 403은 공유 안내', async () => {
    await expect(readSchoolCalendar(fakeGraph(() => new GraphError(401, 'x')), S, '2027-03-01', '2027-03-07')).rejects.toThrow(/다시 열어/);
    await expect(readSchoolCalendar(fakeGraph(() => new GraphError(403, 'x')), S, '2027-03-01', '2027-03-07')).rejects.toThrow(/보기/);
  });
  it('61 선생님 화면 문구에는 관리자용 설정 안내(Entra)가 없다', () => {
    expect(DIRECT_FAIL_MSG).not.toMatch(/Entra|Calendars|Graph/);
  });
});

