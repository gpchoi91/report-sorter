import { entraAppWhere } from './env';

/** '팀즈 과제에서 가져오기'(teamsWork.ts)의 권한 이름과 안내 글. 로그인 코드(scopeConsent)도 쓰므로 다른 서비스를 부르지 않는 작은 파일로 둔다 */
export const WORK_PERM = 'EduAssignments.ReadBasic';
export const WORK_SCOPES = [WORK_PERM, 'Team.ReadBasic.All'].map((s) => `https://graph.microsoft.com/${s}`);
export const WORK_NAME = '팀즈 과제에서 가져오기';

// ---------------------------------------------------------------- 권한 안내 글

/** 관리자에게 보낼 글 */
export function workAdminRequest(clientId?: string): string {
  return (
    `편의 기능의 '${WORK_NAME}'를 쓰려면 학교 관리자 동의가 필요해요. ${entraAppWhere(clientId, true)}에서 Microsoft Graph 위임 권한 ${WORK_PERM}(없으면 '권한 추가')에 '관리자 동의 허용'을 눌러 주세요. ` +
    '성적은 읽지 않고, 선생님이 교사로 있는 수업 팀의 과제와 제출물만 읽는 권한이에요.'
  );
}

export function workConsentText(): string {
  return `'${WORK_NAME}'는 학교 관리자가 과제 읽기 권한(${WORK_PERM})을 승인해야 쓸 수 있습니다. 승인한 뒤 앱을 닫았다 다시 열어 주세요. 다른 기능은 그대로 쓸 수 있습니다.`;
}

export function workStoppedText(): string {
  return "권한 확인 창을 두 번 닫아, 앱을 닫았다 다시 열 때까지 창을 띄우지 않습니다. 다시 연 뒤 창에서 '동의'(Accept)를 누르거나, '관리자 승인 필요'가 보이면 관리자에게 부탁해 주세요.";
}

export function workDeclinedText(): string {
  return "Microsoft 권한 확인 창이 닫혔습니다. 실수였다면 '다시 하기'를 눌러 주세요. 창에 '관리자 승인 필요'가 보였다면 관리자에게 부탁해 주세요.";
}

export function workNoticeText(): string {
  return "팀즈 과제를 읽으려면 Microsoft 권한 확인 창이 한 번 뜰 수 있습니다(영어일 수 있음). '동의'(Accept) 단추가 보이면 누르고, '관리자 승인 필요'(Need admin approval)가 보이면 창을 닫아 주세요.";
}
