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

/** 웹 앱이 Teams 안에서 열렸을 때 넣는다(app.openLink). undefined로 빼면 보통 링크로 돌아간다 */
export function setHostLinkOpener(fn: HostLinkOpener | undefined): void {
  hostOpener = fn;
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

/** 새 창을 열지 못했을 때 안내(주소 복사) */
export const OPEN_FAILED_TITLE = '새 창을 열지 못했어요';
export const OPEN_FAILED_TEXT = '아래 주소를 복사해 브라우저 주소창에 붙여 넣어 주세요.';
