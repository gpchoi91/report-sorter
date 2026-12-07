import { digestDates, digestHtml, digestTitle, isDigestTitle } from './todayDigest';

describe('todayDigest', () => {
  it('07:20 전이면 오늘부터, 주말·공휴일 건너뜀', () => {
    expect(digestDates(new Date(2026, 11, 24, 7, 0), 3)).toEqual(['2026-12-24', '2026-12-28', '2026-12-29']);
    expect(digestDates(new Date(2026, 11, 24, 8, 0), 1)).toEqual(['2026-12-28']);
  });
  it('고른 칸만 넣는다', () => {
    const h = digestHtml('2026-12-08', ['classes', 'meal'], { classes: ['1교시 104 통과'], meal: ['중식: 밥'] });
    expect(h).toContain('1교시 104 통과');
    expect(h).toContain('중식: 밥');
    expect(h).not.toContain('바뀐 수업');
  });
  it('제목', () => {
    expect(isDigestTitle(digestTitle('A@x.kr', '2026-12-08'))).toBe(true);
    expect(digestTitle('A@x.kr', '2026-12-08')).toBe('한눈에|a@x.kr|2026-12-08');
  });
});
