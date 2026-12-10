import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react';

/**
 * 다른 기능 안의 탭으로 옮긴 기능(회람 확인 → 채팅 보내기, 설문 결과 모으기 → 보고서 올리기)의 상태.
 * 관리 › 기능 켜기·끄기에서 정한 그대로: open = 탭을 씀, paused = 탭에 '점검 중' 안내, hidden = 탭 없음.
 */
export interface ISubState {
  state: 'open' | 'paused' | 'hidden';
  note?: string;
  /** 관리자라서 열린 것: 선생님께는 지금 이렇게 보임 */
  adminView?: 'paused' | 'hidden';
}

/** 부모 기능이 이 탭을 처음 열게 할 때(바로가기·관리 화면 '열기 →'). n이 바뀌면 다시 그 탭으로 */
export interface ISubOpen {
  key: string;
  n: number;
}

/** 관리자에게만: 선생님께는 아직 숨김·점검 중인 탭이라는 한 줄 */
export function SubAdminNote(p: { name: string; view: 'paused' | 'hidden' }): React.ReactElement {
  return (
    <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 12 } }}>
      ‘{p.name}’은(는) 지금 선생님께 {p.view === 'hidden' ? '보이지 않습니다(숨김)' : '점검 중으로 보입니다'}. 관리자라서 열렸습니다. ⚙️ 관리 › 기능 켜기·끄기의 &lsquo;다른 기능 안의 탭&rsquo;에서 바꿉니다.
    </MessageBar>
  );
}

/** 점검 중인 탭 안내 */
export function SubPaused(p: { name: string; note?: string }): React.ReactElement {
  return (
    <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 12 } }}>
      ‘{p.name}’은(는) 지금 점검 중이라 쓸 수 없습니다.{p.note ? ` ${p.note}` : ' 곧 다시 열립니다.'}
    </MessageBar>
  );
}
