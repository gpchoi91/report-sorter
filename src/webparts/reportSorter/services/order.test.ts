import { dropIndex, reorder } from './order';

describe('끌어서 순서 바꾸기', () => {
  it('뺀 자리에 넣는다', () => {
    expect(reorder(['a', 'b', 'c', 'd'], 0, 2)).toEqual(['b', 'c', 'a', 'd']);
    expect(reorder(['a', 'b', 'c', 'd'], 3, 0)).toEqual(['d', 'a', 'b', 'c']);
    expect(reorder(['a', 'b'], 0, 5)).toEqual(['a', 'b']);
  });
  it('높이로 놓을 자리를 고른다', () => {
    const mids = [10, 30, 50];
    expect(dropIndex(mids, 0)).toBe(0);
    expect(dropIndex(mids, 20)).toBe(1);
    expect(dropIndex(mids, 45)).toBe(2);
    expect(dropIndex(mids, 99)).toBe(2);
    expect(dropIndex([], 5)).toBe(0);
  });
});
