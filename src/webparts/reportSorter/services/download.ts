/** Teams 데스크톱 앱 안(웹뷰)인가: a 태그 내려받기가 아무 반응 없이 끝날 수 있다(U-23) */
export function inTeamsDesktop(ua: string = typeof navigator !== 'undefined' ? navigator.userAgent || '' : ''): boolean {
  return /\bTeams\//i.test(ua) || (/Electron\//i.test(ua) && /Teams/i.test(ua));
}

export const DOWNLOAD_HINT = '내려받기가 시작되지 않으면 Teams 데스크톱 앱이 내려받기를 막았을 수 있습니다. 이 앱을 브라우저(웹 Teams나 SharePoint)에서 열어 다시 받아 주세요.';

/**
 * 만든 파일을 내려받게 한다(브라우저 다운로드).
 * 내려받기가 막혔는지 알 수 없는 곳(Teams 데스크톱)이면 화면에 보일 안내를 돌려준다(U-23)
 */
export function saveBlob(blob: Blob, name: string): string | undefined {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
  return inTeamsDesktop() ? DOWNLOAD_HINT : undefined;
}

/** 파일 이름에 못 쓰는 글자 바꾸기 */
export function safeFileName(s: string): string {
  return s.replace(/[\\/:*?"<>|#%]/g, '_').replace(/\s+/g, ' ').trim();
}

export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
