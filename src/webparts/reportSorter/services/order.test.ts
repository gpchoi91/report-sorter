import { dropIndex, dropIndexGrid, gridColumns, moveAmong, reorder } from './order';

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

describe('1.65 처음 화면 타일 바둑판 끌기', () => {
  // 3칸 × 2줄(칸 100×80, 간격 10)
  const box = (i: number): { left: number; top: number; width: number; height: number } => ({ left: (i % 3) * 110, top: Math.floor(i / 3) * 90, width: 100, height: 80 });
  const boxes = [0, 1, 2, 3, 4].map(box);
  test('올라간 칸의 순번', () => {
    expect(dropIndexGrid(boxes, 50, 40, 4)).toBe(0);
    expect(dropIndexGrid(boxes, 160, 130, 0)).toBe(4);
  });
  test('칸 사이·빈 자리는 가장 가까운 칸', () => {
    expect(dropIndexGrid(boxes, 105, 40, 4)).toBe(0);
    expect(dropIndexGrid(boxes, 250, 150, 0)).toBe(4); // 6번째 빈 자리 → 마지막 칸
  });
  test('사라진 칸은 고르지 않음', () => {
    expect(dropIndexGrid([undefined, box(1)], 10, 10, 1)).toBe(1);
  });
  test('줄 칸 수', () => {
    expect(gridColumns(boxes)).toBe(3);
    expect(gridColumns([])).toBe(1);
  });
  test('숨긴 타일 자리는 그대로 두고 보이는 것만 옮김', () => {
    const full = ['a', 'b', 'c', 'd', 'e'];
    const vis = ['a', 'c', 'e']; // b·d 숨김
    expect(moveAmong(full, vis, 2, 0)).toEqual(['e', 'a', 'b', 'c', 'd']);
    expect(moveAmong(full, vis, 0, 1)).toEqual(['b', 'c', 'a', 'd', 'e']);
    expect(moveAmong(full, vis, 0, 0)).toBe(full);
    expect(moveAmong(full, ['x', 'a'], 0, 1)).toBe(full);
  });
  test('관리자가 숨긴 기능(보이지도 않고 끌 수도 없음)도 내 순서에서 자리를 지킴', () => {
    // 전체: 내 순서 [c, x, a, b] (x = 지금 나에게 안 보이는 기능)
    const full = ['c', 'x', 'a', 'b'];
    expect(moveAmong(full, ['c', 'a', 'b'], 2, 0)).toEqual(['b', 'c', 'x', 'a']);
    expect(moveAmong(full, ['c', 'a', 'b'], 0, 2)).toEqual(['x', 'a', 'b', 'c']);
  });
  test('줄 높이가 다른 바둑판(설명 길이 차이)도 첫 줄 칸 수', () => {
    const b = [
      { left: 0, top: 0, width: 100, height: 120 },
      { left: 110, top: 0, width: 100, height: 200 },
      { left: 0, top: 210, width: 100, height: 80 }
    ];
    expect(gridColumns(b)).toBe(2);
  });
  test('마지막 줄 빈자리(마지막 칸 오른쪽)는 맨 끝', () => {
    expect(dropIndexGrid(boxes, 300, 130, 0)).toBe(4);
    expect(dropIndexGrid(boxes, 500, 130, 0)).toBe(4);
  });
});
