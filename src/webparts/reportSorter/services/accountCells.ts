/**
 * 학생 명단 표의 계정 칸(수업 명단·우리 반). 화면과 테스트가 같은 규칙을 쓰게 따로 둔다(검토 5회차 F10, F11).
 * - 첫 열 이름은 '#'이 아니라 '순번'
 * - 센스쿨 계정 열은 목록에 한 학생이라도 있을 때만 둔다(받기 전이면 열 없음)
 * - 빈 칸은 MS 계정처럼 '—'
 */

export const BLANK_CELL = '—';
export const ORDER_HEAD = '순번';

export interface IAccountRow {
  email?: string;
  senAccount?: string;
}

/** 센스쿨 계정 열을 둘지(한 학생이라도 값이 있을 때만) */
export function showSenColumn(list: IAccountRow[]): boolean {
  return list.some((s) => !!(s.senAccount || '').trim());
}

/** 사진 칸 머리글(사진이 한 장이라도 있는 표에만, 이름 바로 앞) */
export const PHOTO_HEAD = '사진';

/** 수업 명단 표 머리글. photo: 이 표 학생 가운데 사진이 있는 학생이 있을 때만 true(showPhotoColumn) */
export function courseListHead(list: IAccountRow[], photo?: boolean): string[] {
  return [ORDER_HEAD, '학번', ...(photo ? [PHOTO_HEAD] : []), '이름', 'MS 계정', ...(showSenColumn(list) ? ['센스쿨 계정'] : [])];
}

/** 칸 글자(비었으면 '—') */
export function accountCell(v: string | undefined): string {
  const t = (v || '').trim();
  return t || BLANK_CELL;
}

/**
 * '센스쿨 계정 복사' 단추: 한 줄에 하나씩 복사할 글과 끝난 뒤 알림. 센스쿨 계정이 있는 학생이 없으면 undefined(단추 안 보임)
 */
export function senCopy(list: IAccountRow[]): { text: string; count: number; missing: number; done: string } | undefined {
  const ids = list.map((s) => (s.senAccount || '').trim()).filter((x) => !!x);
  if (!ids.length) return undefined;
  const missing = list.length - ids.length;
  return {
    text: ids.join('\n'),
    count: ids.length,
    missing,
    done: `${ids.length}명 센스쿨 계정을 복사했습니다(한 줄에 하나${missing > 0 ? `, 센스쿨 계정 없는 학생 ${missing}명 제외` : ''}).`
  };
}

/** 'MS 계정 복사' 끝난 뒤 알림(센스쿨 계정 복사와 같은 모양으로 끝남, 검토 6회차 G10) */
export function msCopyDone(count: number, missing: number): string {
  return `${count}명 MS 계정을 복사했습니다(Teams·Outlook 받는 사람 칸에 붙여 넣기${missing > 0 ? `, MS 계정 없는 학생 ${missing}명 제외` : ''}).`;
}
