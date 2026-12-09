import { dropIndex, reorder } from './order';

describe('끌어서 순서 바꾸기', () => {
  it('뺀 자리에 넣는다', () => {
    expect(reorder(['a', 'b', 'c', 'd'], 0, 2)).toEqual(['b', 'c', 'a', 'd']);
    expect(reorder(['a', 'b', 'c', 'd'], 3, 0)).toEqual(['d', 'a', 'b', 'c']);
    expect(reorder(['a', 'b'], 0, 5)).toEqual(['a', 'b']);
  });
  it('가리킨 자리에 놓는다(아래로 끌어도 한 칸 더 가지 않음)', () => {
    const mids = [10, 30, 50, 70];
    // 0번 줄을 조금만 움직이면 그대로
    expect(dropIndex(mids, 14, 0)).toBe(0);
    // 0번 줄을 1번 줄 가운데를 지나 아래 절반에 두면 1번 자리
    expect(dropIndex(mids, 35, 0)).toBe(1);
    // 맨 아래까지
    expect(dropIndex(mids, 99, 0)).toBe(3);
    // 3번 줄을 맨 위로
    expect(dropIndex(mids, 0, 3)).toBe(0);
    expect(dropIndex(mids, 40, 3)).toBe(2);
    expect(dropIndex([], 5, 0)).toBe(0);
  });
  it('사라진 줄(Infinity)은 위 줄로 세지 않는다', () => {
    expect(dropIndex([10, Infinity, 50], 60, 0)).toBe(1);
    expect(dropIndex([10, 30, 50], 5, 1)).toBe(0);
    expect(dropIndex([10, 30, 50], 40, 1)).toBe(1);
  });
});
