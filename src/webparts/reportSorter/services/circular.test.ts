import { ICircularState, circularHtml, excerpt, hasConfirmed, isOverdue, isRecipient, newCircularId, pool, randomTag, progressOf, receiptEmail, receiptFile } from './circular';

const base: ICircularState = {
  c: {
    id: '20261207-090000-t077',
    title: '연수 <안내>',
    body: '첫 줄\n둘째 줄',
    by: '최기쁨',
    byEmail: 't077@x.kr',
    byId: 'u0',
    at: '2026-12-07T00:00:00.000Z',
    due: '2026-12-09',
    to: [
      { id: 'a', name: '김철수', email: 'a@x.kr' },
      { id: 'b', name: '이영희', email: 'B@x.kr' }
    ],
    files: [{ name: '안내.hwp', url: 'https://s/f', size: 10 }]
  },
  receipts: [{ email: 'b@x.kr', at: '2026-12-07T01:00:00Z' }]
};

describe('회람', () => {
  it('번호는 시각과 계정', () => {
    expect(newCircularId('T077@daejin.sen.hs.kr', new Date(2026, 11, 7, 9, 5, 3))).toBe('20261207-090503-t077');
    expect(newCircularId('T077@daejin.sen.hs.kr', new Date(2026, 11, 7, 9, 5, 3), randomTag())).toMatch(/^20261207-090503-t077-[0-9a-z]{3}$/);
  });
  it('확인 파일 이름 ↔ 이메일', () => {
    expect(receiptFile('B@x.kr')).toBe('확인 b@x.kr.json');
    expect(receiptEmail('확인 b@x.kr.json')).toBe('b@x.kr');
    expect(receiptEmail('회람.json')).toBeUndefined();
  });
  it('받는 사람·확인 여부(대소문자 무시)', () => {
    expect(isRecipient(base.c, 'b@X.kr')).toBe(true);
    expect(isRecipient(base.c, 'z@x.kr')).toBe(false);
    expect(hasConfirmed(base, 'B@x.kr')).toBe(true);
    expect(hasConfirmed(base, 'a@x.kr')).toBe(false);
    const p = progressOf(base);
    expect(p.done.map((x) => x.name)).toEqual(['이영희']);
    expect(p.waiting.map((x) => x.name)).toEqual(['김철수']);
  });
  it('기한 지남(마감이면 아님)', () => {
    expect(isOverdue(base.c, '2026-12-10')).toBe(true);
    expect(isOverdue(base.c, '2026-12-09')).toBe(false);
    expect(isOverdue({ ...base.c, closed: true }, '2026-12-10')).toBe(false);
  });
  it('채팅 문구는 HTML을 이스케이프하고 기한·첨부·바로가기를 넣는다', () => {
    const h = circularHtml({ c: base.c, name: '김철수', appName: '앱', link: 'https://l' });
    expect(h).toContain('[회람] 연수 &lt;안내&gt;');
    expect(h).toContain('12월 9일(수)까지');
    expect(h).toContain('첫 줄<br>둘째 줄');
    expect(h).toContain('href="https://s/f"');
    expect(h).toContain('href="https://l"');
    expect(circularHtml({ c: base.c, appName: '앱', remind: true })).toContain('[회람 확인 요청]');
  });
  it('본문 앞부분', () => {
    expect(excerpt('가'.repeat(200), 10)).toBe('가'.repeat(10) + '…');
  });
  it('pool은 순서를 지킨다', async () => {
    const r = await pool([3, 1, 2], 2, async (x) => x * 2);
    expect(r).toEqual([6, 2, 4]);
  });
});
