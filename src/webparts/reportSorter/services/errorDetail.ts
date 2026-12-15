/**
 * 오류 글 = 한국어 첫 줄 + 관리자용 원문(R5U-12).
 * 화면은 DetailText(components/ViewBoundary)로 원문을 접은 '관리자용 자세히' 안에 보인다.
 * 접지 못하는 곳에서는 첫 줄 뒤에 '관리자용 자세히: …'로 이어 보인다(영어 원문이 첫 줄을 차지하지 않게).
 */
export const DETAIL_SPLIT = '\n관리자용 자세히: ';

/** 한국어 첫 줄에 원문(있으면, 길면 자름)을 붙인다 */
export function withDetail(text: string, raw?: string, max = 300): string {
  const r = String(raw || '').trim();
  return r ? `${text}${DETAIL_SPLIT}${r.length > max ? `${r.slice(0, max)}…` : r}` : text;
}

/** 첫 줄과 원문으로 나눈다(원문이 없으면 detail은 undefined) */
export function splitDetail(text: string): { text: string; detail?: string } {
  const s = String(text || '');
  const at = s.indexOf(DETAIL_SPLIT);
  return at < 0 ? { text: s } : { text: s.slice(0, at), detail: s.slice(at + DETAIL_SPLIT.length) };
}

/** 앱이 만든 한국어 글인지(한글이 있으면 그대로 보여도 됨) */
export function hasKorean(s: string): boolean {
  return /[가-힣]/.test(String(s || ''));
}
