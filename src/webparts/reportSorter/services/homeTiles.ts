/** 처음 화면 타일: 선생님별 크기·순서 값 다루기(1.65) */
import { orderFeatures } from './config';
import { moveAmong } from './order';

export type TileSize = 'small' | 'large';

/** 저장된 크기(손으로 고쳐 깨진 값 포함)를 읽는다. 고른 적 없으면 휴대폰은 이름만, PC는 설명까지 */
export function tileSizeOf(raw: unknown, phone: boolean): TileSize {
  return raw === 'small' || raw === 'large' ? raw : phone ? 'small' : 'large';
}

/** 저장된 기능 목록(순서·숨김)을 글자 키만, 겹치지 않게 */
export function cleanKeys(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const out: string[] = [];
  raw.forEach((k) => {
    if (typeof k === 'string' && k && out.indexOf(k) < 0) out.push(k);
  });
  return out;
}

/**
 * 처음 화면 순서: 관리자 순서(adminOrdered, ⚙️ 관리 포함 가능) 위에 내 순서를 얹는다. ⚙️ 관리는 늘 끝.
 * 내 순서에 없는 기능(새 기능 등)은 관리자 순서대로 뒤에.
 */
export function homeOrder<T extends { key: string }>(adminOrdered: T[], myOrder: string[]): T[] {
  const rest = adminOrdered.filter((f) => f.key !== 'admin');
  return [...orderFeatures(rest, myOrder), ...adminOrdered.filter((f) => f.key === 'admin')];
}

/** 끌어 옮긴 뒤 저장할 내 순서. 결과가 학교(관리자) 순서와 같으면 빈 순서(앞으로 관리자 순서를 따라감) */
export function nextMyOrder(full: string[], visible: string[], from: number, to: number, school: string[]): string[] {
  const next = moveAmong(full, visible, from, to);
  return next.join() === school.join() ? [] : next;
}
