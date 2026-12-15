/**
 * 상단 '🤖 도우미에게 묻기' 단추가 여는 학교 도우미(Microsoft 365 Copilot에 학교 계정으로 공유한 에이전트, 10회차 g7).
 * 주소는 여기 한 곳에만 둔다. 에이전트를 다시 만들거나 공유 링크가 바뀌면 이 상수를 고쳐 배포한다(웹·API 운영 배포).
 */
export const HELPER_AGENT_URL =
  'https://m365.cloud.microsoft/chat/?titleId=T_7c182d7a-546f-6e7c-515c-f3de7a84a953&source=embedded-builder';

/** 단추 글(좁은 화면에서는 앞 '도우미'만 남김) */
export const HELPER_AGENT_LABEL = '도우미에게 묻기';

/** 좁은 화면(600px 이하)에서도 남기는 앞부분(🤖 하나로는 뜻을 알기 어려워, 11회차 R11U-11) */
export const HELPER_AGENT_SHORT = '도우미';

/** 앱 밖(새 창)으로 나간다는 표시. 화면 읽기 프로그램은 aria-label의 '(새 창)'을 읽는다 */
export const HELPER_AGENT_OUT = '↗';

/** 단추에 마우스를 올리면 보이는 글 */
export const HELPER_AGENT_TITLE = 'Microsoft 365 Copilot의 학교 도우미를 엽니다(새 창)';

/** 선생님용 안내(처음 화면 안내 상자·관리 안내). **글자**는 굵게 */
export const HELPER_AGENT_NOTE = '상단 **🤖 도우미에게 묻기**는 학교 계정으로 Microsoft 365 Copilot의 학교 도우미를 엽니다(새 창, Teams 앱 안에서는 기본 브라우저).';

/** 인수인계(새 학년도 체크리스트·인수인계 문서·2.4.1에서 바뀐 것 ⑨) */
export const HELPER_AGENT_HANDOVER_NOTE =
  '상단 ‘🤖 도우미에게 묻기’ 단추는 학교 계정으로 공유한 Microsoft 365 Copilot 에이전트(학교 도우미)를 새 창으로 엽니다(Teams 앱 안에서는 Teams JS app.openLink로 기본 브라우저에, 웹은 새 탭). ' +
  '주소는 소스 src/webparts/reportSorter/services/helperAgent.ts의 HELPER_AGENT_URL 한 곳에 있어, 에이전트를 다시 만들거나 공유 링크가 바뀌면 이 상수를 고쳐 다시 배포합니다(웹·API 운영 배포, Teams 탭은 운영 웹 주소를 열어 함께 바뀜).';
