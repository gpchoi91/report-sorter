/** Teams 데스크톱 앱 안(웹뷰)인가: a 태그 내려받기가 아무 반응 없이 끝날 수 있다(U-23) */
export function inTeamsDesktop(ua: string = typeof navigator !== 'undefined' ? navigator.userAgent || '' : ''): boolean {
  return /\bTeams\//i.test(ua) || (/Electron\//i.test(ua) && /Teams/i.test(ua));
}

export const DOWNLOAD_HINT = '내려받기가 시작되지 않으면 Teams 데스크톱 앱이 내려받기를 막았을 수 있습니다. 이 앱을 브라우저(웹 Teams나 SharePoint)에서 열어 다시 받아 주세요.';

/** 내려받기 안내 상자 id(한 번에 하나만) */
export const DOWNLOAD_NOTE_ID = 'rs-download-note';
/** 안내 상자를 저절로 닫는 시간 */
const NOTE_MS = 20000;
let noteTimer: ReturnType<typeof setTimeout> | undefined;

/**
 * Teams 데스크톱 내려받기 안내를 화면 아래에 잠깐 띄운다(R3U-20). 어느 화면에서 내려받든 saveBlob 한 곳에서 띄우므로
 * 화면마다 안내를 따로 붙이지 않아도 된다. 이미 떠 있으면 다시 쓰고 시간만 늘린다. 닫기 단추와 읽어 주기(status)가 있다
 */
export function showDownloadNote(text: string = DOWNLOAD_HINT): void {
  if (typeof document === 'undefined' || !document.body) return;
  let box = document.getElementById(DOWNLOAD_NOTE_ID);
  if (!box) {
    box = document.createElement('div');
    box.id = DOWNLOAD_NOTE_ID;
    box.setAttribute('role', 'status');
    box.setAttribute('aria-live', 'polite');
    box.style.cssText =
      'position:fixed;left:50%;bottom:16px;transform:translateX(-50%);z-index:1000000;max-width:min(560px,calc(100vw - 32px));' +
      'box-sizing:border-box;display:flex;gap:12px;align-items:flex-start;padding:10px 12px;border-radius:4px;' +
      'background:#fff4ce;color:#323130;border:1px solid #c8c6c4;box-shadow:0 4px 12px rgba(0,0,0,.18);font-size:14px;line-height:1.45';
    const msg = document.createElement('span');
    msg.className = 'rs-download-note-text';
    const close = document.createElement('button');
    close.type = 'button';
    close.textContent = '닫기';
    close.setAttribute('aria-label', '내려받기 안내 닫기');
    close.style.cssText = 'flex:none;border:1px solid #8a8886;background:#fff;color:#323130;border-radius:2px;padding:2px 10px;cursor:pointer;font-size:13px';
    close.onclick = () => hideDownloadNote();
    box.appendChild(msg);
    box.appendChild(close);
    document.body.appendChild(box);
  }
  const t = box.querySelector('.rs-download-note-text');
  if (t) t.textContent = `⬇️ ${text}`;
  if (noteTimer) clearTimeout(noteTimer);
  noteTimer = setTimeout(hideDownloadNote, NOTE_MS);
}

/** 내려받기 안내 닫기 */
export function hideDownloadNote(): void {
  if (noteTimer) clearTimeout(noteTimer);
  noteTimer = undefined;
  if (typeof document === 'undefined') return;
  const box = document.getElementById(DOWNLOAD_NOTE_ID);
  if (box) box.remove();
}

/**
 * 만든 파일을 내려받게 한다(브라우저 다운로드).
 * 내려받기가 막혔는지 알 수 없는 곳(Teams 데스크톱)이면 화면 아래에 안내를 띄우고(R3U-20) 그 안내 글을 돌려준다(U-23).
 * opts.note = false: 부르는 화면이 결과 막대에 안내를 직접 붙일 때(같은 글이 두 번 보이지 않게)
 */
export function saveBlob(blob: Blob, name: string, opts: { note?: boolean } = {}): string | undefined {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
  if (!inTeamsDesktop()) return undefined;
  if (opts.note !== false) showDownloadNote();
  return DOWNLOAD_HINT;
}

/** 파일 이름에 못 쓰는 글자 바꾸기 */
export function safeFileName(s: string): string {
  return s.replace(/[\\/:*?"<>|#%]/g, '_').replace(/\s+/g, ' ').trim();
}

export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
