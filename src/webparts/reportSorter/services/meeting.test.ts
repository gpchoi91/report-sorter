import { Avail, DAY_COLUMNS, DAY_START, DAY_END, STEP, busyAt, calendarErr, draftProblem, eventBody, firstFree, loadAvailability, localStamp, meetingHtml, meetingWhen, matchRows, parseAvailability, scheduleWhy, slotCount, WHY_NO_MAILBOX, slotsOf, weekdayIndex } from './meeting';
import { GraphError } from './graph';

const d = { title: ' 협의 ', date: '2026-12-08', start: '15:00', minutes: 30, online: true, location: '협의실', note: '자료 <확인>\n둘째 줄' };

describe('모임 예약', () => {
  it('시각을 만든다', () => {
    expect(localStamp('2026-12-08', 15 * 60 + 30)).toBe('2026-12-08T15:30:00');
    expect(localStamp('2026-12-31', 24 * 60 + 10)).toBe('2027-01-01T00:10:00');
    expect(meetingWhen(d)).toBe('12월 8일(화) 15:00~15:30');
    expect(weekdayIndex('2026-12-08')).toBe(1);
    expect(weekdayIndex('2026-12-06')).toBe(-1);
  });

  it('입력 확인', () => {
    const now = new Date(2026, 11, 7, 8, 0);
    expect(draftProblem(d, now)).toBeUndefined();
    expect(draftProblem({ ...d, title: ' ' }, now)).toMatch(/제목/);
    expect(draftProblem({ ...d, start: '' }, now)).toMatch(/시작/);
    expect(draftProblem({ ...d, date: '2026-12-06' }, now)).toMatch(/지난/);
  });

  it('일정 본문', () => {
    const b = eventBody(d, [{ name: '김철수', email: 'a@x.kr' }]) as Record<string, unknown> & { start: { dateTime: string; timeZone: string }; end: { dateTime: string }; body: { content: string } };
    expect(b.subject).toBe('협의');
    expect(b.start).toEqual({ dateTime: '2026-12-08T15:00:00', timeZone: 'Korea Standard Time' });
    expect(b.end.dateTime).toBe('2026-12-08T15:30:00');
    expect(b.isOnlineMeeting).toBe(true);
    expect(b.onlineMeetingProvider).toBe('teamsForBusiness');
    expect(b.location).toEqual({ displayName: '협의실' });
    expect(b.body.content).toBe('자료 &lt;확인&gt;<br>둘째 줄');
    expect(b.attendees).toEqual([{ emailAddress: { address: 'a@x.kr', name: '김철수' }, type: 'required' }]);
    const off = eventBody({ ...d, online: false, location: ' ' }, []);
    expect(off.isOnlineMeeting).toBeUndefined();
    expect(off.location).toBeUndefined();
  });

  it('채팅 안내', () => {
    const h = meetingHtml({ d, joinUrl: 'https://teams/join', name: '김철수', count: 3 });
    expect(h).toContain('김철수 선생님, 모임에 초대합니다.');
    expect(h).toContain('12월 8일(화) 15:00~15:30');
    expect(h).toContain('href="https://teams/join"');
    expect(h).toContain('👥 3명');
    expect(meetingHtml({ d, count: 2 })).not.toContain('👥');
    expect(meetingHtml({ d: { ...d, note: '' } })).not.toContain('blockquote');
  });

  it('바쁜 시간 칸(08:00~17:00, 30분)', () => {
    expect(slotCount()).toBe(18);
    const view = '00000000000000222200';
    const a = parseAvailability(view);
    expect(a.length).toBe(18);
    expect(a[14]).toBe('2');
    expect(parseAvailability('01')[5]).toBe('?');
    expect(slotsOf('15:00', 30)).toEqual([14]);
    expect(slotsOf('14:10', 60)).toEqual([12, 13, 14]);
    const avail: { [e: string]: Avail[] } = { 'a@x': a, 'b@x': parseAvailability('0'.repeat(18)) };
    expect(busyAt(avail, '15:00', 30)).toEqual(['a@x']);
    expect(busyAt(avail, '14:00', 30)).toEqual([]);
    expect(firstFree({ 'a@x': parseAvailability('2'.repeat(6) + '0'.repeat(10)) }, 60)).toBe('11:00');
  });

  it('바쁜 시간을 20명씩 묻는다', async () => {
    const calls: { body: { schedules: string[] }; scopes?: string[] }[] = [];
    const graph = {
      call: async (_m: string, _p: string, body?: unknown, _h?: Record<string, string>, scopes?: string[]): Promise<unknown> => {
        const b = body as { schedules: string[] };
        calls.push({ body: b, scopes });
        return {
          value: b.schedules.map((s, i) =>
            i === 0 ? { scheduleId: s.toUpperCase(), error: { responseCode: 'ErrorMailRecipientNotFound', message: 'x' } } : { scheduleId: s, availabilityView: '2'.repeat(16) }
          )
        };
      }
    };
    const emails = Array.from({ length: 25 }, (_, i) => `t${i}@x`).concat('T1@x');
    const r = await loadAvailability(graph as never, emails, '2026-12-08');
    expect(calls.length).toBe(2);
    expect(calls[0].body.schedules.length).toBe(20);
    expect(calls[0].scopes).toEqual(['https://graph.microsoft.com/Calendars.ReadWrite']);
    expect(Object.keys(r.avail).length).toBe(25);
    expect(r.avail['t0@x'][0]).toBe('?');
    expect(r.why['t0@x']).toBe(WHY_NO_MAILBOX);
    expect(r.code['t0@x']).toBe('ErrorMailRecipientNotFound');
    expect(r.noMailbox).toEqual(['t0@x', 't20@x']);
    expect(r.avail['t1@x'][0]).toBe('2');
    expect(r.why['t1@x']).toBeUndefined();
  });

  it('못 읽은 분은 로그인 주소(upn)로 묶어서 한 번 더 묻는다', async () => {
    const asked: string[][] = [];
    const graph = {
      call: async (_m: string, _p: string, body?: unknown): Promise<unknown> => {
        const b = body as { schedules: string[] };
        asked.push(b.schedules);
        return {
          value: b.schedules.map((s) =>
            s.indexOf('upn') === 0 ? { scheduleId: s, availabilityView: '0'.repeat(18) } : { scheduleId: s, error: { responseCode: 'ErrorMailRecipientNotFound' } }
          )
        };
      }
    };
    const r = await loadAvailability(
      graph as never,
      [{ email: 'a@x', upn: 'upn-a@x' }, { email: 'b@x', upn: 'B@x' }, { email: 'c@x', upn: 'upn-c@x' }],
      '2026-12-08'
    );
    expect(asked).toEqual([['a@x', 'b@x', 'c@x'], ['upn-a@x', 'upn-c@x']]);
    expect(r.avail['a@x'][0]).toBe('0');
    expect(r.why['a@x']).toBeUndefined();
    expect(r.why['b@x']).toBe(WHY_NO_MAILBOX);
    expect(r.noMailbox).toEqual(['b@x']);
  });

  it('줄 짝짓기: scheduleId 먼저, 줄 수가 같을 때만 순서로', () => {
    expect(Object.keys(matchRows(['a@x', 'b@x'], [{ scheduleId: 'alias@x', availabilityView: '2' }, { scheduleId: 'A@x', availabilityView: '0' }])).sort()).toEqual(['a@x', 'b@x']);
    const m = matchRows(['a@x', 'b@x'], [{ scheduleId: 'alias@x', availabilityView: '2' }, { scheduleId: 'A@x', availabilityView: '0' }]);
    expect(m['a@x'].availabilityView).toBe('0');
    expect(m['b@x'].availabilityView).toBe('2');
    // 줄이 빠지면 순서로 맞추지 않는다
    const n = matchRows(['a@x', 'b@x', 'c@x'], [{ scheduleId: 'alias@x', availabilityView: '2' }, { scheduleId: 'c@x', availabilityView: '0' }]);
    expect(Object.keys(n)).toEqual(['c@x']);
  });

  it('빈 응답·모르는 오류는 짧은 공통 문구', async () => {
    const graph = {
      call: async (): Promise<unknown> => ({ value: [{ scheduleId: 'a@x' }, { scheduleId: 'b@x', error: { responseCode: 'ErrorNoFreeBusyAccess' } }] })
    };
    const r = await loadAvailability(graph as never, ['a@x', 'b@x', 'c@x'], '2026-12-08');
    expect(r.why['a@x']).toBe('일정을 가져오지 못했습니다');
    expect(r.why['b@x']).toMatch(/공유하지 않은/);
    expect(r.why['c@x']).toBe('일정을 가져오지 못했습니다');
    expect(r.noMailbox).toEqual([]);
  });

  it('getSchedule 오류를 쉬운 말로', () => {
    expect(scheduleWhy({ responseCode: 'ErrorMailRecipientNotFound' })).toBe(WHY_NO_MAILBOX);
    expect(scheduleWhy({ message: "The recipient couldn't be found" })).toBe(WHY_NO_MAILBOX);
    expect(scheduleWhy({ responseCode: 'ErrorServerBusy' })).toMatch(/잠시/);
    expect(scheduleWhy({ responseCode: 'ErrorItemNotFound', message: 'not found' })).toBe('일정을 가져오지 못했습니다');
    expect(scheduleWhy(undefined)).toBe('일정을 가져오지 못했습니다');
  });

  it('권한 오류 안내', () => {
    expect(calendarErr(new GraphError(403, 'Access is denied'))).toMatch(/Calendars\.ReadWrite/);
    expect(calendarErr(new Error('AADSTS65001: consent'))).toMatch(/관리자 동의/);
    expect(calendarErr(new Error('그냥'))).toBe('그냥');
    expect(calendarErr(new GraphError(401, 'MailboxNotEnabledForRESTAPI'))).toMatch(/메일함이 없어/);
    expect(calendarErr(new GraphError(404, 'REST API is not yet supported for this mailbox.', 'MailboxNotEnabledForRESTAPI'))).toMatch(/메일함이 없어/);
  });

  it('교시 칸이 Outlook 30분 칸과 빈틈없이 맞는다', () => {
    let t = DAY_START;
    DAY_COLUMNS.forEach((c) => {
      expect(c.from).toBe(t);
      expect((c.to - c.from) % STEP).toBe(0);
      t = c.to;
    });
    expect(t).toBe(DAY_END);
    expect(DAY_COLUMNS.find((c) => c.label === '점심')!.from).toBe(12 * 60 + 30);
  });
});
