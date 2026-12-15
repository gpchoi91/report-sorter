import {
  AUTO_BY,
  autoAcceptOn,
  autoInfoHtml,
  decisionHtml,
  doubleBooked,
  IDutyDay,
  IDutyRequest,
  overlappingRequests,
  requestStillValid,
  DUTY_KINDS,
  dayLabel,
  dutyCounts,
  dutyPool,
  stampOf,
  planFromRows,
  schoolYearRange,
  dutiesOf,
  entriesOf,
  lastBefore,
  nextWeek,
  parseRequests,
  parseRoster,
  rotate,
  runs,
  schoolDaysBefore,
  sk,
  splitNames,
  weekdays,
  IDraftStore,
  keepPlanDraft,
  keptPlanCount,
  planDraftKey,
  restorePlanDraft
} from './duty';
import { notifyWindow, parseRemindTitle, planReminders, remindTitle } from './dutyRemind';
import { isoToSerial } from './enrollment';

const HEAD = ['날짜', '요일', '지도', '자리', '선생님', '비고'];
const [chapel, , gate] = DUTY_KINDS;

describe('당번표 읽기(한 줄 = 한 사람)', () => {
  const values = [
    HEAD,
    [isoToSerial('2026-12-08'), '화', '경건반 감독', '감독 1', '김가', ''],
    [isoToSerial('2026-12-08'), '화', '아침 정문지도', '정문', '최라', ''],
    ['2026-12-07', '월', '아침 정문지도', '상생문', '김가', '연수'],
    ['2026-12-07', '월', '아침 정문지도', '정문', '', ''],
    ['', '', '', '', '', '']
  ];
  const r = parseRoster(values, "'당번표'!A1:F6");
  it('날짜별로 묶고 행 번호를 기억', () => {
    expect(r.days.map((d) => d.date)).toEqual(['2026-12-07', '2026-12-08']);
    expect(r.days[0].note).toBe('연수');
    expect(r.days[0].rows[sk('gate', '정문')]).toBe(5);
    expect(r.days[0].cells[sk('gate', '정문')]).toBeUndefined();
    expect(r.layout.teacher).toBe(4);
  });
  it('내 당번', () => {
    expect(dutiesOf(r.days, '김가').map((d) => `${d.date} ${d.kind.key} ${d.slot}`)).toEqual(['2026-12-07 gate 상생문', '2026-12-08 chapel 감독 1']);
  });
  it('자리 순서대로, 정하지 않은 자리도', () => {
    const e = entriesOf(r.days[1], gate, [{ name: '상생문' }, { name: '정문' }]);
    expect(e).toEqual([{ slot: '정문', name: '최라' }]);
    expect(entriesOf(r.days[1], chapel, [{ name: '감독 2' }])).toEqual([{ slot: '감독 1', name: '김가' }]);
  });
  it('지난번 마지막', () => {
    expect(lastBefore(r.days, gate, [{ name: '정문' }, { name: '상생문' }], '2026-12-09')).toBe('최라');
  });
});

describe('변경 요청 읽기', () => {
  it('머리글로 열 찾기', () => {
    const head = ['번호', '요청 일시', '지도', '날짜', '자리', '요청 선생님', '요청 이메일', '바꿀 선생님', '바꿀 이메일', '맞바꿀 날짜', '사유', '상태'];
    const row = ['R1', '2026-12-06 09:00', '아침 정문지도', isoToSerial('2026-12-08'), '정문', '최라', '', '홍길동', '', '', '출장', '대기'];
    const q = parseRequests([head, row], "'변경 요청'!A1:L2");
    expect(q.requests[0]).toMatchObject({ id: 'R1', date: '2026-12-08', slot: '정문', from: '최라', to: '홍길동', status: '대기', row: 2 });
  });
});

describe('순번 돌리기', () => {
  it('빈 칸만, 지난번 다음 사람부터', () => {
    const out = rotate(['d1', 'd2'], ['정문', '상생문'], ['가', '나', '다'], { d1: { 정문: '기존' } }, true, '나');
    expect(out).toEqual({ d1: { 상생문: '다' }, d2: { 정문: '가', 상생문: '나' } });
  });
  it('이름 나누기', () => {
    expect(splitNames('가, 나\n다;라')).toEqual(['가', '나', '다', '라']);
  });
  it('이어진 행 묶기', () => {
    expect(runs([{ row: 5, value: 'a' }, { row: 3, value: 'b' }, { row: 4, value: 'c' }, { row: 9, value: 'd' }])).toEqual([
      { row: 3, values: ['b', 'c', 'a'] },
      { row: 9, values: ['d'] }
    ]);
  });
});

describe('날짜', () => {
  it('평일만', () => {
    expect(weekdays('2026-12-04', '2026-12-08')).toEqual(['2026-12-04', '2026-12-07', '2026-12-08']);
  });
  it('다음 주', () => {
    expect(nextWeek('2026-12-06')).toEqual({ from: '2026-12-07', to: '2026-12-11' });
    expect(nextWeek('2026-12-09')).toEqual({ from: '2026-12-14', to: '2026-12-18' });
  });
  it('요일 표시', () => {
    expect(dayLabel('2026-12-07')).toBe('12월 7일(월)');
  });
  it('며칠 전은 주말을 세지 않음', () => {
    expect(schoolDaysBefore('2026-12-07', 1)).toBe('2026-12-04');
    expect(schoolDaysBefore('2026-12-09', 2)).toBe('2026-12-07');
    expect(schoolDaysBefore('2026-12-09', 0)).toBe('2026-12-09');
    expect(schoolDaysBefore('2026-12-14', 5)).toBe('2026-12-07');
  });
});

describe('예약 알림', () => {
  it('제목으로 알림 구분', () => {
    const t = remindTitle({ cc: false, kind: 'gate', date: '2026-12-08', before: 1, rest: '정문 1' });
    expect(t).toBe('당번|gate|2026-12-08|1|정문 1');
    expect(parseRemindTitle(t)).toEqual({ cc: false, kind: 'gate', date: '2026-12-08', before: 1, rest: '정문 1' });
    expect(parseRemindTitle('당번사본|gate|2026-12-08|0|a@x')).toMatchObject({ cc: true, rest: 'a@x' });
    expect(parseRemindTitle('2학년 3반 12-08')).toBeUndefined();
  });
  it('알림 날·사본·지난 알림·계정 없음', () => {
    const p = planReminders({
      kind: gate,
      days: [
        {
          date: '2026-12-08',
          entries: [
            { slot: '정문', name: '최라', email: 'c@x' },
            { slot: '상생문', name: '없음' }
          ]
        }
      ],
      befores: [0, 1, 3],
      cc: [{ name: '담당', email: 'm@x' }],
      today: '2026-12-04',
      sender: '나',
      html: () => 'h',
      ccHtml: () => 'c'
    });
    // 3일 전(12/3)은 지남 → 0일 전(12/8)·1일 전(12/7)만, 각각 당번 1 + 사본 1
    expect(p.past).toBe(1);
    expect(p.missing).toEqual(['없음']);
    expect(p.items.map((x) => `${x.NotifyDate} ${x.ToEmail}`)).toEqual(['2026-12-08 c@x', '2026-12-08 m@x', '2026-12-07 c@x', '2026-12-07 m@x']);
  });
  it('알림이 걸려 있을 수 있는 날', () => {
    expect(notifyWindow(['2026-12-08'], '2026-12-04', 2)).toEqual(['2026-12-04', '2026-12-07', '2026-12-08']);
  });
});

describe('당번 정하기: 횟수·엑셀 입력', () => {
  it('학년도는 3월부터 다음 해 2월까지', () => {
    expect(schoolYearRange('2026-12').from).toBe('2026-03-01');
    expect(schoolYearRange('2027-02').label).toBe('2026학년도');
  });
  it('선생님별 횟수: 명단 이름으로 맞추고 0번도 보이며 적은 순', () => {
    const c = dutyCounts(
      [
        { date: '2026-12-01', name: '김가상' },
        { date: '2026-11-03', name: '김가상(사회)' },
        { date: '2026-12-02', name: '박가' },
        { date: '2026-12-03', name: '' }
      ],
      ['김가상(사회)', '최나상', '박가'],
      { from: '2026-12-01', to: '2026-12-31' }
    );
    expect(c.map((x) => [x.name, x.month, x.year])).toEqual([
      ['최나상', 0, 0],
      ['박가', 1, 1],
      ['김가상(사회)', 1, 2]
    ]);
  });
  it('입력 양식 읽기: 자리 열만, 빈 칸은 지우기, 날짜는 여러 꼴', () => {
    const rows = [
      ['🍱 중식지도 12월 당번 입력 양식'],
      ['날짜', '요일', '1층', '2 층', '3층', '비고'],
      ['2026-12-01', '화', '김가', '', '박나', ''],
      [String(isoToSerial('2026-12-02')), '수', '최다', '이라', '', ''],
      ['2026-12-03T00:00:00.000Z', '목', '', '', '', ''],
      ['', '', '누구', '', '', ''],
      ['아무거나', '', '김가', '', '', '']
    ];
    const r = planFromRows(rows, ['1층', '2층', '4층']);
    expect(r.cells['2026-12-01']).toEqual({ '1층': '김가', '2층': '' });
    expect(r.cells['2026-12-02']).toEqual({ '1층': '최다', '2층': '이라' });
    expect(r.cells['2026-12-03']).toEqual({ '1층': '', '2층': '' });
    expect(r.extra).toEqual(['3층']);
    expect(r.missing).toEqual(['4층']);
    expect(r.badDates).toBe(2);
  });
});

describe('당번 서는 계정', () => {
  it('t000@ 계정만(이메일 없으면 그대로)', () => {
    expect(dutyPool([{ name: '가', email: 't012@daejin.sen.hs.kr' }, { name: '나', email: 's003@daejin.sen.hs.kr' }, { name: '다', email: '' }]).map((x: { name: string }) => x.name)).toEqual(['가', '다']);
  });
});

describe('엑셀 날짜 숫자 일시', () => {
  it('46364.565… → 날짜 시각', () => {
    expect(stampOf(46363.565277777778)).toBe('2026-12-07 13:34');
    expect(stampOf('2026-12-07 09:10')).toBe('2026-12-07 09:10');
  });
  it("칸의 '없음'은 순번·횟수에서 빠진다", () => {
    const cur = { '2026-12-07': { a: '없음', b: '' } };
    expect(rotate(['2026-12-07'], ['a', 'b'], ['김가'], cur, false)).toEqual({ '2026-12-07': { b: '김가' } });
    expect(dutyCounts([{ date: '2026-12-07', name: '없음' }], ['김가'], { from: '2026-12-01', to: '2026-12-31' })).toEqual([{ name: '김가', month: 0, year: 0 }]);
  });
});


describe('겹치는 당번 변경 요청', () => {
  const day = (date: string, cells: Record<string, string>): IDutyDay => ({ date, cells, rows: {}, note: '' });
  // A: 12/17 정문, B: 12/15 정문, C: 12/16 정문
  const days = [
    day('2026-12-15', { [sk('gate', '정문')]: 'B' }),
    day('2026-12-16', { [sk('gate', '정문')]: 'C' }),
    day('2026-12-17', { [sk('gate', '정문')]: 'A' })
  ];
  const req = (id: string, from: string, date: string, to: string, swapDate: string, status: IDutyRequest['status'] = '대기'): IDutyRequest => ({
    row: 0, id, at: '', kind: '아침 정문지도', date, slot: '정문', from, fromEmail: '', to, toEmail: '', swapDate, reason: '', status, by: '', byAt: '', answer: ''
  });
  const bToA = req('1', 'B', '2026-12-15', 'A', '2026-12-17');

  it('B→A 맞바꾸기가 대기 중일 때 C가 A의 같은 날로 요청하면 겹친다고 알려 준다', () => {
    const cToA = { kind: '아침 정문지도', date: '2026-12-16', slot: '정문', from: 'C', to: 'A', swapDate: '2026-12-17' };
    expect(overlappingRequests(cToA, [bToA]).map((x) => x.id)).toEqual(['1']);
  });
  it('처리 끝난 요청·다른 지도·관계없는 날은 겹침이 아니다', () => {
    const other = { kind: '아침 정문지도', date: '2026-12-16', slot: '정문', from: 'C', to: 'D', swapDate: '' };
    expect(overlappingRequests(other, [bToA])).toEqual([]);
    expect(overlappingRequests({ ...other, to: 'A', swapDate: '2026-12-17' }, [{ ...bToA, status: '수락' }])).toEqual([]);
    expect(overlappingRequests({ ...other, kind: '중식지도', to: 'A', swapDate: '2026-12-17' }, [bToA])).toEqual([]);
  });
  it('B→A를 먼저 수락해 당번표가 바뀌면 C→A(같은 날 맞바꾸기)는 처리할 수 없는 요청이 된다', () => {
    const cToA = req('2', 'C', '2026-12-16', 'A', '2026-12-17');
    expect(requestStillValid(cToA, days)).toBe(true);
    const after = [
      day('2026-12-15', { [sk('gate', '정문')]: 'A' }),
      day('2026-12-16', { [sk('gate', '정문')]: 'C' }),
      day('2026-12-17', { [sk('gate', '정문')]: 'B' })
    ];
    expect(requestStillValid(cToA, after)).toBe(false);
  });
  it('같은 날 같은 지도 두 자리를 서게 되면 경고한다', () => {
    const d = [day('2026-12-15', { [sk('gate', '정문')]: 'B', [sk('gate', '상생문')]: 'A' })];
    expect(doubleBooked(req('3', 'B', '2026-12-15', 'A', ''), d, 'A')[0]).toMatch(/이미 아침 정문지도 상생문/);
    expect(doubleBooked(req('3', 'B', '2026-12-15', 'D', ''), d, 'D')).toEqual([]);
  });
});

describe('겹침 판정 예외', () => {
  const base = { kind: '아침 정문지도', date: '2026-12-15', slot: '정문', from: 'B', to: 'A', swapDate: '2026-12-17' };
  const pend = (o: Partial<IDutyRequest>): IDutyRequest =>
    ({ row: 0, id: 'x', at: '', fromEmail: '', toEmail: '', reason: '', status: '대기', by: '', byAt: '', answer: '', ...base, ...o } as IDutyRequest);
  it('이름 표기가 달라도(괄호·선생님·과목) 같은 분으로 본다', () => {
    expect(overlappingRequests({ ...base, from: 'C', date: '2026-12-16', to: 'A 선생님' }, [pend({ to: 'A(영어)' })])).toHaveLength(1);
  });
  it('지도 이름을 모르는 요청끼리는 겹침으로 보지 않는다', () => {
    expect(overlappingRequests({ ...base, kind: '없는 지도' }, [pend({ kind: '없는 지도', id: 'y' })])).toEqual([]);
  });
  it('담당자에게 맡긴 요청(바꿀 선생님 없음)은 요청한 분의 그날만 본다', () => {
    expect(overlappingRequests({ ...base, to: '', swapDate: '', from: 'A', date: '2026-12-17' }, [pend({})])).toHaveLength(1);
    expect(overlappingRequests({ ...base, to: '', swapDate: '', from: 'D', date: '2026-12-18' }, [pend({})])).toEqual([]);
  });
});

describe('자동 허락', () => {
  const r = { kind: '아침 정문지도', date: '2026-12-15', slot: '정문', from: 'B', to: 'A', swapDate: '2026-12-17' };
  it('지도별로 켜고 끈다', () => {
    expect(autoAcceptOn({ duty: { autoAccept: { gate: true } } } as never, 'gate')).toBe(true);
    expect(autoAcceptOn({ duty: { autoAccept: { gate: true } } } as never, 'lunch')).toBe(false);
    expect(autoAcceptOn({} as never, 'gate')).toBe(false);
  });
  it('자동 허락 채팅은 제목과 처리 줄이 다르다', () => {
    const h = decisionHtml(r, { accept: true, by: AUTO_BY, forTo: true, appName: '앱' });
    expect(h).toMatch(/자동 허락\]/);
    expect(h).toMatch(/처리: 자동 허락/);
    expect(h).not.toMatch(/자동 허락 선생님/);
    expect(autoInfoHtml(r, { appName: '앱' })).toMatch(/맞바꾸기/);
    // 자동 허락 때문에 밀려 자동 거절된 요청에는 '자동 허락' 처리 줄이 붙지 않는다
    const rej = decisionHtml(r, { accept: false, by: AUTO_BY, answer: '먼저 처리된 다른 요청 때문에', appName: '앱' });
    expect(rej).toMatch(/거절/);
    expect(rej).not.toMatch(/처리: 자동 허락/);
    expect(rej).not.toMatch(/자동 허락 선생님/);
  });
  it('띄어 쓴 이름과 붙여 쓴 이름도 같은 분으로 본다', () => {
    const pend = { row: 0, id: 'p', at: '', fromEmail: '', toEmail: '', reason: '', status: '대기', by: '', byAt: '', answer: '', ...r, to: '김철수' } as IDutyRequest;
    expect(overlappingRequests({ ...r, from: 'C', date: '2026-12-16', to: '김 철수' }, [pend])).toHaveLength(1);
  });
});

describe('[3회차] 저장하지 않은 당번 칸 지켜 두기(당번 화면을 떠났다 돌아와도)', () => {
  const mem = (): IDraftStore & { m: { [k: string]: string } } => {
    const m: { [k: string]: string } = {};
    return { m, getItem: (k) => m[k], setItem: (k, v) => (m[k] = v), removeItem: (k) => delete m[k] };
  };
  const key = planDraftKey('Me@X');
  const excel: { [k: string]: string } = { '2026-12-21|lunch/지도 1': '가나', '2026-12-21|lunch/지도 2': '' };
  const cur = (d: string, k: string): string => excel[`${d}|${k}`] || '';

  it('적어 두고, 다시 불러오고, 비면 지운다', () => {
    const s = mem();
    keepPlanDraft(s, key, 'lunch', '2026-12', { '2026-12-21': { 'lunch/지도 1': '다라', 'lunch/지도 2': '마바' } }, cur);
    expect(keptPlanCount(s, key)).toEqual({ kind: 'lunch', month: '2026-12', n: 2 });
    const r = restorePlanDraft(s, key, ['lunch'], cur)!;
    expect(r.draft).toEqual({ '2026-12-21': { 'lunch/지도 1': '다라', 'lunch/지도 2': '마바' } });
    expect(r.dropped).toBe(0);
    keepPlanDraft(s, key, 'lunch', '2026-12', {}, cur);
    expect(keptPlanCount(s, key)).toBeUndefined();
  });

  it('그사이 엑셀에서 바뀐 칸은 버리고(덮어쓰지 않게), 엑셀과 같아진 칸은 뺀다. 내가 맡지 않은 지도면 불러오지 않는다', () => {
    const s = mem();
    keepPlanDraft(s, key, 'lunch', '2026-12', { '2026-12-21': { 'lunch/지도 1': '다라', 'lunch/지도 2': '마바' } }, (d, k) => (k.endsWith('1') ? '바사' : ''));
    const r = restorePlanDraft(s, key, ['lunch'], cur)!;
    expect(r.draft).toEqual({ '2026-12-21': { 'lunch/지도 2': '마바' } });
    expect(r.dropped).toBe(1);
    expect(restorePlanDraft(s, key, ['gate'], cur)).toBeUndefined();
    expect(restorePlanDraft(s, planDraftKey('other@x'), ['lunch'], cur)).toBeUndefined();
  });

  it('깨진 값·저장소가 없거나 막힌 경우에도 멈추지 않는다', () => {
    const s = mem();
    s.m[key] = '{깨짐';
    expect(restorePlanDraft(s, key, ['lunch'], cur)).toBeUndefined();
    expect(keptPlanCount(undefined, key)).toBeUndefined();
    const blocked: IDraftStore = {
      getItem: () => {
        throw new Error('막힘');
      },
      setItem: () => {
        throw new Error('막힘');
      },
      removeItem: () => undefined
    };
    expect(() => keepPlanDraft(blocked, key, 'lunch', '2026-12', { '2026-12-21': { 'lunch/지도 1': '다라' } }, cur)).not.toThrow();
    expect(restorePlanDraft(blocked, key, ['lunch'], cur)).toBeUndefined();
  });
});
