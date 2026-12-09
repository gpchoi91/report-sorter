/**
 * 지도 당번 변경 요청의 '처리 중' 표(답변 칸에 적는 '#처리중:시각-임의값|복구 정보'): 만들기·읽기·멈춤 판정.
 * duty.ts에서 다시 내보낸다.
 */

/** 답변 칸을 가진 요청 줄 */
export interface IHasAnswer {
  answer: string;
}

export const CLAIM_MARK = '#처리중:';
/** 이보다 오래된 '처리 중'은 처리하는 분이 아직 하고 있는 것으로 본다(양보 판정 기준) */
export const CLAIM_STALE_MS = 3 * 60 * 1000;
/** 기기 시계 차이 여유: 표의 시각은 건 사람 기기 시계라, 멈춤 판정에는 이만큼 더 기다린다(양보 판정은 3분 그대로) */
export const CLAIM_CLOCK_SLACK_MS = 2 * 60 * 1000;
/** 멈춤 판정까지(처리 중 3분 + 시계 여유 2분) */
export const CLAIM_STUCK_MS = CLAIM_STALE_MS + CLAIM_CLOCK_SLACK_MS;
/** 화면 안내용: 몇 분 지나면 멈춘 것으로 보나 */
export const CLAIM_STUCK_MIN = Math.round(CLAIM_STUCK_MS / 60000);

/** 처리 중 표에 함께 적는 칸 하나: 원래 칸 글자(old)와 이 요청이 쓰는 글자(value) */
export interface IClaimCell {
  date: string;
  /** sk(지도, 자리) */
  key: string;
  old: string;
  value: string;
}

/** 처리 중 표에 함께 적는 복구 정보: 담당자가 고른 선생님(요청 줄의 '바꿀 선생님'은 수락 마무리 때만 쓴다)과 쓰는 칸 */
export interface IClaimInfo {
  to?: string;
  toEmail?: string;
  cells?: IClaimCell[];
}

/** 답변 칸의 처리 중 표에서 '#처리중:시각-임의값' 부분만(복구 정보 빼고). 처리 중 표가 아니면 '' */
export function claimToken(answer: string): string {
  if ((answer || '').indexOf(CLAIM_MARK) !== 0) return '';
  const i = answer.indexOf('|');
  return i < 0 ? answer : answer.slice(0, i);
}

/** 처리 중 표의 복구 정보(없거나 읽을 수 없으면 빈 객체) */
export function claimInfo(r: IHasAnswer): IClaimInfo {
  const a = r.answer || '';
  if (a.indexOf(CLAIM_MARK) !== 0) return {};
  const i = a.indexOf('|');
  if (i < 0) return {};
  try {
    const o = JSON.parse(a.slice(i + 1)) as IClaimInfo;
    if (!o || typeof o !== 'object') return {};
    const cells = Array.isArray(o.cells)
      ? o.cells.filter((c) => c && typeof c.date === 'string' && typeof c.key === 'string').map((c) => ({ date: c.date, key: c.key, old: String(c.old || ''), value: String(c.value || '') }))
      : undefined;
    return { to: o.to ? String(o.to) : undefined, toEmail: o.toEmail ? String(o.toEmail) : undefined, cells };
  } catch {
    return {};
  }
}

/** 처리 중 표 + 복구 정보 → 답변 칸 글자 */
export function claimAnswer(token: string, info: IClaimInfo): string {
  const o: IClaimInfo = {};
  if (info.to) o.to = info.to;
  if (info.toEmail) o.toEmail = info.toEmail;
  if (info.cells && info.cells.length) o.cells = info.cells;
  return Object.keys(o).length ? `${token}|${JSON.stringify(o)}` : token;
}

export function claimTime(r: IHasAnswer): number {
  if ((r.answer || '').indexOf(CLAIM_MARK) !== 0) return 0;
  return Number(claimToken(r.answer).slice(CLAIM_MARK.length).split('-')[0]) || 0;
}

/** '처리 중' 표시가 멈춘 지 오래됐나(창을 닫는 등으로 끝나지 못함): 5분 넘게 지났거나, 5분 넘게 미래(시계가 많이 빠른 기기) */
export function claimStale(r: IHasAnswer, now: number = Date.now()): boolean {
  const t = claimTime(r);
  return !t || now - t > CLAIM_STUCK_MS || t - now > CLAIM_STUCK_MS;
}

/** 양보 판정: 다른 분의 '처리 중'이 아직 하고 있는 것인가(원래 3분 기준. 시계가 5분 넘게 빠른 표는 멈춘 것으로) */
export function claimActive(r: IHasAnswer, now: number = Date.now()): boolean {
  const t = claimTime(r);
  return !!t && now - t <= CLAIM_STALE_MS && t - now <= CLAIM_STUCK_MS;
}

/** 멈춘 것으로 볼 때까지 남은 분(이미 멈췄으면 0) */
export function claimLeftMin(r: IHasAnswer, now: number = Date.now()): number {
  if (claimStale(r, now)) return 0;
  return Math.max(1, Math.ceil((claimTime(r) + CLAIM_STUCK_MS - now) / 60000));
}

/** '…처리하고 있습니다' 뒤에 붙이는 남은 시간 안내 */
export function claimWaitText(r: IHasAnswer, now: number = Date.now()): string {
  const m = claimLeftMin(r, now);
  return m ? `약 ${m}분 뒤 이어서 처리할 수 있습니다.` : '';
}

/** 내 처리 중 표가 아니게 되어 멈춘 오류(이때 당번표는 건드리지 않았다) */
export interface ITakenError extends Error {
  taken?: boolean;
}

/** 화면에 보일 답변(처리 중 표는 숨김) */
export function shownAnswer(r: IHasAnswer): string {
  return r.answer.indexOf(CLAIM_MARK) === 0 ? '' : r.answer;
}
