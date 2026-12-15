import { IDialogFooterStyles } from '@fluentui/react';

/**
 * 대화상자 단추 줄(DialogFooter) 공통 모양(8회차 더하기 B).
 * Fluent 기본은 단추 줄이 한 줄 flex라 단추가 좁아지면 글자가 단어 중간에서 끊겼다('저장하/고 나가/기').
 *  - 단추 글자는 한 줄로(white-space: nowrap), 단추 폭은 글자에 맞춘다(줄어들지 않음).
 *  - 한 줄에 다 안 들어가면 단추째 다음 줄로 넘긴다.
 *  - 휴대폰처럼 좁은 화면에서는 단추를 세로로 쌓고 폭을 꽉 채운다.
 * ReportSorter의 테마(components.DialogFooter)로 앱 안 모든 DialogFooter에 한 번에 들어간다
 * (확인 창 useConfirm·useSaveConfirm·useCopyFallback과 각 화면의 Dialog 포함).
 *
 * 9회차(R9U-3·R9U-4):
 *  - 좁은 화면에서 세로로 쌓을 때 주 단추(PrimaryButton)를 늘 맨 위로(order). 화면마다 DOM 순서가 달라도
 *    같은 손가락 자리에 같은 종류의 단추가 온다. 일부러 '취소'를 위에 두는 창은 주 단추에 KEEP_ORDER_CLASS를
 *    붙여 이 규칙에서 뺀다. 지금은 M365 간편 관리센터 실행 확인(ConfirmRun: 빨간 단추·계정 수 입력 확인)만 예외이고,
 *    지우기 확인 창·시트도 주 단추가 위다(10회차 R10U-7: 예외를 그 창 하나로 받아들임).
 *  - 좁은 화면(단추가 꽉 찬 폭)에서는 글자가 단추보다 길면 띄어쓰기 자리에서만 줄을 바꾼다(keep-all).
 *    넓은 화면은 한 줄 그대로(단추째 다음 줄로 넘김).
 */
export const NARROW_DIALOG_MEDIA = '@media screen and (max-width: 479px)';

/** 좁은 화면에서도 DOM 순서를 지킬 주 단추에 붙이는 클래스(위험한 실행 확인: '취소'를 위에) */
export const KEEP_ORDER_CLASS = 'rsKeepOrder';

/** 좁은 화면에서 단추 글이 넘칠 때: 띄어쓰기 자리에서만 줄 바꿈, 단추 높이는 글에 맞춤 */
const NARROW_WRAP = {
  '.ms-Button': { width: '100%', height: 'auto', minHeight: 32, whiteSpace: 'normal' },
  '.ms-Button-label': { whiteSpace: 'normal', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: '1.35' }
};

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
      [NARROW_DIALOG_MEDIA]: {
        margin: 0,
        selectors: {
          ...NARROW_WRAP,
          [`:has(> .ms-Button--primary:not(.${KEEP_ORDER_CLASS}))`]: { order: -1 }
        }
      }
    }
  }
};
