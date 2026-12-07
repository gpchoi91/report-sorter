/** 앱 버전(package.json과 같이 올린다) */
export const APP_VERSION = '1.37.0';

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
