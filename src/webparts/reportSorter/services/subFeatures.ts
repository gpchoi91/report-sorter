import { IFeatureState } from './config';

/**
 * 다른 기능 안의 탭으로 옮긴 기능(1.81): 처음 화면 타일은 없고, 켜기·끄기(설정 features.{key})는 그 탭에 그대로 쓴다.
 * 예전 바로가기('circular:번호', 'survey')와 세션에 남은 기능 이름은 부모 기능의 그 탭으로 연다.
 */
export const SUB_FEATURES: { [key: string]: { parent: string; tab: string; stateKey?: string } } = {
  circular: { parent: 'chat', tab: 'circular' },
  survey: { parent: 'upload', tab: 'survey' },
  // 팀즈 과제에서 가져오기: 따로 탭이 아니라 '보고서 올리기' 탭 안의 고르기(켜기·끄기는 여기서)
  teamsWork: { parent: 'upload', tab: 'upload' },
  // 1.90.2: '보고서 확인하기'는 우리 반 › 보고서 탭과 같은 내용이라 탭으로 합침.
  // 켜기·끄기는 새 칸(features.homeroomTab)에: 예전 타일을 '숨김'으로 둔 학교에서 우리 반의 보고서 탭까지 사라지지 않게
  homeroom: { parent: 'myclass', tab: 'reports', stateKey: 'homeroomTab' }
};

export const isSub = (k: string): boolean => !!k && Object.prototype.hasOwnProperty.call(SUB_FEATURES, k);

/** 켜기·끄기를 적는 설정 칸 이름(features.{이것}) */
export function subStateKey(k: string): string {
  return (isSub(k) && SUB_FEATURES[k].stateKey) || k;
}

/** 열 기능 이름(탭으로 옮긴 기능이면 부모 기능) */
export function parentOf(k: string): string {
  return isSub(k) ? SUB_FEATURES[k].parent : k;
}

/**
 * 탭 상태: open = 탭이 보이고 씀, paused = 탭에 '점검 중' 안내, hidden = 탭 없음.
 * 관리자는 '관리자만'(점검 중·숨김)이어도 연다(타일의 '관리자로 열기'와 같음). '관리자·담당자'는 담당자가 없어 관리자만.
 */
export function subTabState(st: IFeatureState, admin: boolean): { state: 'open' | 'paused' | 'hidden'; note?: string; adminView?: 'paused' | 'hidden' } {
  if (st.mode === 'all') return { state: 'open' };
  if (admin) return { state: 'open', adminView: st.mode === 'managers' || st.hide ? 'hidden' : 'paused' };
  if (st.mode === 'managers') return { state: 'hidden' };
  return st.hide ? { state: 'hidden' } : { state: 'paused', note: st.note };
}
