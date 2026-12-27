/**
 * 앱 기능 key의 한국어 이름. 웹(관리 화면)과 API(오류 문구)가 함께 쓴다.
 * React를 가져오지 않는다(API 묶음에도 들어감).
 */
export const FEATURE_NAME: { [k: string]: string } = {
  chat: '채팅 보내기',
  classChange: '수업 변경·시험 감독 안내',
  upload: '보고서 올리기',
  homeroom: '보고서 확인하기',
  volunteer: '봉사활동 기록하기',
  lookup: '수업·분반 조회',
  schedule: '시간표 확인',
  enrollment: '학적변동',
  duty: '지도 당번',
  exam: '시험 감독 알림',
  circular: '회람 확인',
  training: '연수증 제출',
  rooms: '특별실 예약',
  survey: '설문 결과 모으기',
  teamsWork: '팀즈 과제에서 가져오기',
  myclass: '우리 반',
  m365: 'M365 간편 관리센터',
  ttMake: '시간표 짜기',
  classAssign: '반 배정',
  dept: '부서 공간',
  admin: '관리'
};

/** 기능 key의 한국어 이름(없으면 key 그대로) */
export function featureLabel(key: string): string {
  return Object.prototype.hasOwnProperty.call(FEATURE_NAME, key) ? FEATURE_NAME[key] : key;
}
