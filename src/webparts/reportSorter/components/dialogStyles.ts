import { IDialogFooterStyles } from '@fluentui/react';

/**
 * 대화상자 단추 줄(DialogFooter) 공통 모양(8회차 더하기 B).
 * Fluent 기본은 단추 줄이 한 줄 flex라 단추가 좁아지면 글자가 단어 중간에서 끊겼다('저장하/고 나가/기').
 *  - 단추 글자는 한 줄로(white-space: nowrap), 단추 폭은 글자에 맞춘다(줄어들지 않음).
 *  - 한 줄에 다 안 들어가면 단추째 다음 줄로 넘긴다.
 *  - 휴대폰처럼 좁은 화면에서는 단추를 세로로 쌓고 폭을 꽉 채운다.
 * ReportSorter의 테마(components.DialogFooter)로 앱 안 모든 DialogFooter에 한 번에 들어간다
 * (확인 창 useConfirm·useSaveConfirm·useCopyFallback과 각 화면의 Dialog 포함).
 */
export const NARROW_DIALOG_MEDIA = '@media screen and (max-width: 479px)';

export const dialogFooterStyles: Partial<IDialogFooterStyles> = {
  actionsRight: {
    flexWrap: 'wrap',
    rowGap: 8,
    selectors: {
      [NARROW_DIALOG_MEDIA]: { flexDirection: 'column', alignItems: 'stretch', marginRight: 0 }
    }
  },
  action: {
    flex: '0 0 auto',
    maxWidth: '100%',
    selectors: {
      '.ms-Button': { whiteSpace: 'nowrap', maxWidth: '100%' },
      '.ms-Button-label': { whiteSpace: 'nowrap' },
      [NARROW_DIALOG_MEDIA]: { margin: 0, selectors: { '.ms-Button': { width: '100%' } } }
    }
  }
};
