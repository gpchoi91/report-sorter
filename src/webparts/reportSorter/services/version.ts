/** 앱 버전(package.json과 같이 올린다) */
export const APP_VERSION = '2.4.1';

/** '내 설정' 창 맨 아래에 보이는 버전 글(8회차 더하기 C) */
export function appVersionLabel(version: string = APP_VERSION): string {
  return `편의 기능 ${version}`;
}

/** 앱이 쓰는 Microsoft Graph 위임 권한 */
export const REQUIRED_SCOPES: { scope: string; why: string }[] = [
  { scope: 'User.Read', why: '로그인' },
  { scope: 'User.ReadBasic.All', why: '선생님 찾기' },
  { scope: 'User.Read.All', why: '부서·직함 읽기(채팅 묶음)' },
  { scope: 'GroupMember.Read.All', why: '선생님 명단 그룹 읽기' },
  { scope: 'Sites.ReadWrite.All', why: '보고서·설정·엑셀 읽고 쓰기' },
  { scope: 'Files.ReadWrite', why: '채팅 첨부 파일(내 OneDrive)' },
  { scope: 'Chat.Create', why: '1:1 채팅 만들기' },
  { scope: 'ChatMessage.Send', why: '1:1 채팅 보내기' },
  { scope: 'ChannelMessage.Send', why: '학적변동 채널 알림' },
  { scope: 'Team.ReadBasic.All', why: '알림 팀 고르기' },
  { scope: 'Channel.ReadBasic.All', why: '알림 채널 고르기' }
];

/**
 * 앱이 새 버전으로 바뀌어 옛 화면이 필요한 조각(청크)을 못 받은 오류인가(W-47).
 * 오래 열어 둔 탭에서 Word 만들기(jszip) 같은 동적 import가 실패할 때. 이때는 새로 고치라고 안내한다.
 */
export function isChunkLoadError(e: unknown): boolean {
  const err = (e || {}) as { name?: string; message?: string };
  return (
    err.name === 'ChunkLoadError' ||
    /Failed to fetch dynamically imported module|error loading dynamically imported module|Importing a module script failed|Loading chunk [\w-]+ failed|ChunkLoadError/i.test(err.message || '')
  );
}

/** 새 버전 안내 문구(W-47) */
export const NEW_VERSION_TEXT = '앱이 새 버전으로 바뀌었습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요(쓰던 내용은 먼저 복사해 두세요).';
