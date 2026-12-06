import { dutiesOf, lastBefore, nextWeek, parseRequests, parseRoster, rotate, splitNames, weekdays, DUTY_KINDS, dayLabel } from './duty';
import { isoToSerial } from './enrollment';

const HEAD = ['날짜', '요일', '경건반 1', '경건반 2', '경건반 3', '중식지도 1', '중식지도 2', '정문', '상생문', '비고'];

describe('당번표 읽기', () => {
  const values = [
    HEAD,
    [isoToSerial('2026-12-08'), '화', '김가', '이나', '', '박다', '', '최라', '정마', ''],
    ['2026-12-07', '월', '', '', '', '', '', '홍길동', '김가', '연수'],
    ['', '', '', '', '', '', '', '', '', '']
  ];
  const r = parseRoster(values, "'당번표'!A1:J4");
  it('날짜순, 일련번호·글자 날짜 모두', () => {
    expect(r.days.map((d) => d.date)).toEqual(['2026-12-07', '2026-12-08']);
    expect(r.days[0].row).toBe(3);
    expect(r.days[0].note).toBe('연수');
    expect(r.layout.slotCols['정문']).toBe(7);
  });
  it('내 당번', () => {
    const mine = dutiesOf(r.days, '김가');
    expect(mine.map((d) => `${d.date} ${d.slot}`)).toEqual(['2026-12-07 상생문', '2026-12-08 경건반 1']);
    expect(dutiesOf(r.days, '김가', '2026-12-08')).toHaveLength(1);
  });
  it('지난번 마지막', () => {
    expect(lastBefore(r.days, DUTY_KINDS[2], '2026-12-09')).toBe('정마');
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
});
