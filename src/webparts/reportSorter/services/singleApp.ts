import { isSub, parentOf } from './subFeatures';

/**
 * 기능 하나만 여는 전용 Teams 앱(1.85.0): 「선생님께 채팅」 앱 = 같은 웹 주소에 ?app=chat.
 * 처음 화면·다른 기능 없이 그 기능 화면만 보인다. 운영·테스트 매니페스트는 teams/chat-app/, teams/chat-test-app/.
 */
export type SingleApp = 'chat';

/** title = 기능 이름(화면), app = Teams 왼쪽에 보이는 앱 이름(매니페스트 name.short), entityId = 매니페스트 staticTabs[0].entityId */
export const SINGLE_APPS: { [key in SingleApp]: { title: string; icon: string; app: string; entityId: string } } = {
  chat: { title: '선생님께 채팅 보내기', icon: '💬', app: '선생님께 채팅', entityId: 'chatSend' }
};

/** 「선생님께 채팅」 Teams 앱 매니페스트 id(teams/chat-app, teams/chat-test-app의 id와 같아야 함, singleApp.test.ts가 확인) */
export const SINGLE_APP_IDS = { production: '82a1a845-5efc-4df6-9e30-0f91958d9859', test: '5dabbcd6-7d9c-42d1-8ed8-e321b64dbcf3' };

/** 주소의 ?app= 값 → 전용 앱 이름(모르는 값이면 보통 앱) */
export function singleAppOf(search: string): SingleApp | undefined {
  let v = '';
  try {
    v = (new URLSearchParams(search).get('app') || '').trim().toLowerCase();
  } catch {
    return undefined;
  }
  return Object.prototype.hasOwnProperty.call(SINGLE_APPS, v) ? (v as SingleApp) : undefined;
}

/** 이 전용 앱이 여는 기능인지(그 기능 자체, 또는 그 기능 안의 탭으로 옮긴 기능) */
export function belongsTo(only: SingleApp, key: string): boolean {
  if (!key) return false;
  return key === only || (isSub(key) && parentOf(key) === only);
}

/**
 * 바로가기 값(딥링크 subEntityId·?feature=)을 전용 앱에 맞게 거른다.
 * 'chat:poll:3', 'circular:12'처럼 이 앱 기능이면 그대로, 다른 기능('today', 'duty' 등)이면 버린다(그냥 이 기능을 연다).
 */
export function singleLink(only: SingleApp | undefined, raw: string): string {
  if (!only || !raw) return raw;
  const cut = raw.indexOf(':');
  const key = cut >= 0 ? raw.slice(0, cut) : raw;
  return belongsTo(only, key) ? raw : '';
}
