/**
 * 바깥 링크(Copilot 도우미, Teams 채팅 딥링크 등) 열기(11회차 g3).
 *
 * Teams 탭(iframe·웹뷰) 안에서는 `<a target="_blank">`가 아무 일도 하지 않는 일이 있다(사용자 제보: 팀즈에서 도우미 단추가 안 열림).
 * 공용 화면(src)은 Teams JS를 직접 쓰지 않으므로, 웹 앱(web/main.tsx)이 Teams 안에서 열렸을 때만
 * '바깥 링크 여는 함수'(app.openLink)를 여기에 넣어 준다. 넣은 함수가 없으면(Teams 밖 웹·SPFx 웹 파트) 화면은 지금처럼
 * 보통 링크(target=_blank)로 연다.
 *
 * 순서: 넣어 준 함수(Teams가 기본 브라우저·Teams 화면으로 염) → 안 되면 window.open → 그래도 안 되면 'failed'
 * (화면이 주소 복사 안내를 띄움). 주소나 결과는 콘솔에 찍지 않는다(채팅 딥링크에는 학생 계정이 들어 있음).
 */
export type HostLinkOpener = (url: string) => Promise<void>;

let hostOpener: HostLinkOpener | undefined;
/** 브라우저에서 연 Teams(웹 Teams)인지. 탭이 보통 브라우저 iframe이라 빈 창을 미리 열 수 있다(beginOpen) */
let hostInBrowser = false;

/**
 * 웹 앱이 Teams 안에서 열렸을 때 넣는다(app.openLink). undefined로 빼면 보통 링크로 돌아간다.
 * opts.inBrowser: 웹 Teams(clientType 'web')면 true(12회차 g3, beginOpen 설명)
 */
export function setHostLinkOpener(fn: HostLinkOpener | undefined, opts?: { inBrowser?: boolean }): void {
  hostOpener = fn;
  hostInBrowser = !!(fn && opts && opts.inBrowser);
}

/** Teams 안처럼 앱이 넣어 준 '바깥 링크 여는 함수'가 있는지 */
export function hasHostLinkOpener(): boolean {
  return !!hostOpener;
}

/** host: Teams가 열었음, window: 브라우저 새 창(탭), failed: 못 엶(주소 복사 안내) */
export type OpenResult = 'host' | 'window' | 'failed';

/** 열 수 있는 주소인지(https만. javascript: 같은 주소는 열지 않는다) */
export function isOpenableUrl(url: string): boolean {
  return /^https:\/\/[^\s]+$/i.test(String(url || '').trim());
}

/**
 * 바깥 링크를 연다. 넣어 준 함수가 있으면 그것부터, 실패하면 window.open, 그래도 안 되면 'failed'.
 * win은 시험용(가짜 창)
 */
export async function openExternal(url: string, win: Pick<Window, 'open'> | undefined = typeof window !== 'undefined' ? window : undefined): Promise<OpenResult> {
  if (!isOpenableUrl(url)) return 'failed';
  const opener = hostOpener;
  if (opener) {
    try {
      await opener(url);
      return 'host';
    } catch {
      /* 아래 window.open으로 */
    }
  }
  if (!win) return 'failed';
  try {
    // 'noopener'를 주면 열려도 null이 와서 성공을 알 수 없다. 대신 연 창의 opener를 끊는다
    const w = win.open(url, '_blank');
    if (!w) return 'failed';
    try {
      w.opener = null;
    } catch {
      /* 무시 */
    }
    return 'window';
  } catch {
    return 'failed';
  }
}

/**
 * 주소를 찾은 뒤 여는 열기(12회차 g3, R12C-3·R12U-3·R12F-6). 단추를 누른 뒤 Graph로 파일 주소를 찾아야 하는 곳
 * (주간 계획 Word·PDF, 연수증 파일)에서 누른 그때 부르고, 주소가 나오면 go, 열 것이 없으면 cancel.
 * - 데스크톱·모바일 Teams(넣어 준 함수가 있고 브라우저가 아님): 빈 창을 미리 열지 않는다. 웹뷰는 빈 창을 막거나 바깥 브라우저로
 *   넘기면서 나중에 넣은 주소를 따라 보내지 못한다. 데스크톱·모바일의 app.openLink는 Teams 앱이 직접 여는 것이라 누름 뒤
 *   기다린 다음에 불러도 막히지 않으므로 주소가 나온 뒤 openExternal로 연다. 그것이 실패해 window.open으로 내려가 막히면
 *   'failed'(화면이 주소 복사 창).
 * - 웹 Teams(브라우저)와 Teams 밖(웹·SPFx): 지금처럼 누른 그때 빈 창을 먼저 연다. 웹 Teams의 openLink도 결국 브라우저가 새 탭을
 *   여는 것이라, Graph를 기다린 뒤 부르면 브라우저 팝업 차단(누름 뒤 몇 초까지만 허용, Safari는 더 짧음)에 걸릴 수 있다.
 *   웹 Teams 탭 iframe은 팝업을 허용하므로 미리 연 빈 창이 그대로 쓰인다.
 *   주소가 나오면 그 창으로 보내고, 빈 창이 막혔으면 한 번 더 window.open(막히면 'failed').
 * https 주소만 연다(아니면 미리 연 창을 닫고 'failed'). win은 시험용(가짜 창)
 */
export interface IPendingOpen {
  go(url: string): Promise<OpenResult>;
  cancel(): void;
}

export function beginOpen(win: Pick<Window, 'open'> | undefined = typeof window !== 'undefined' ? window : undefined): IPendingOpen {
  if (hostOpener && !hostInBrowser) return { go: (url) => openExternal(url, win), cancel: () => undefined };
  let w: Window | null = null;
  try {
    w = win ? win.open('', '_blank') : null;
  } catch {
    w = null;
  }
  const close = (): void => {
    try {
      if (w) w.close();
    } catch {
      /* 무시 */
    }
    w = null;
  };
  return {
    go: async (url) => {
      if (!isOpenableUrl(url)) {
        close();
        return 'failed';
      }
      if (w) {
        try {
          w.opener = null;
        } catch {
          /* 무시 */
        }
        try {
          w.location.href = url;
          return 'window';
        } catch {
          close();
        }
      }
      return openExternal(url, win);
    },
    cancel: close
  };
}

/**
 * Teams 안에서 화면 아무 곳의 새 창 링크(a target=_blank, https)를 눌렀을 때 Teams에게 열게 할 주소(12회차 g3).
 * 채팅·회람·주간 계획 본문(safeHtml·wpHtml이 만든 링크)처럼 React 밖에서 그린 링크를 한 곳(문서 클릭 위임)에서 처리한다.
 * 이미 처리한 누름(ExternalLink 등이 기본 동작을 막음), 왼쪽 단추가 아닌 누름, 다운로드 링크(download 속성, blob:),
 * mailto:·사이트 안 링크(#)·http 주소는 건드리지 않는다. Teams 밖(넣어 준 함수 없음)은 늘 undefined.
 * 고치는 칸(주간 계획·채팅 편집기 contenteditable) 안의 링크도 건드리지 않는다: 글자를 고치려고 링크를 누른 것이라
 * 브라우저도 열지 않는다(주간 계획 편집기는 sanitizeWp로 target=_blank 링크를 넣어 둠)
 */
export function linkToCatch(e: { defaultPrevented: boolean; button: number; target: unknown }): string | undefined {
  if (!hostOpener || e.defaultPrevented || e.button !== 0) return undefined;
  const t = e.target as { closest?: (s: string) => Element | null } | null;
  const a = t && typeof t.closest === 'function' ? t.closest('a[href]') : null;
  if (!a || (a.getAttribute('target') || '').toLowerCase() !== '_blank' || a.hasAttribute('download')) return undefined;
  if (a.closest('[contenteditable]:not([contenteditable="false"])')) return undefined;
  const href = (a.getAttribute('href') || '').trim();
  return isOpenableUrl(href) ? href : undefined;
}

/** 새 창을 열지 못했을 때 안내(주소 복사) */
export const OPEN_FAILED_TITLE = '새 창을 열지 못했습니다';
export const OPEN_FAILED_TEXT = '아래 주소를 복사해 브라우저 주소창에 붙여 넣어 주세요.';
