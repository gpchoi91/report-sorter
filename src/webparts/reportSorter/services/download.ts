/** Teams 데스크톱 앱 안(웹뷰)인가: a 태그 내려받기가 아무 반응 없이 끝날 수 있다(U-23) */
export function inTeamsDesktop(ua: string = typeof navigator !== 'undefined' ? navigator.userAgent || '' : ''): boolean {
  return /\bTeams\//i.test(ua) || (/Electron\//i.test(ua) && /Teams/i.test(ua));
}

export const DOWNLOAD_HINT = '내려받기가 시작되지 않으면 Teams 데스크톱 앱이 내려받기를 막았을 수 있습니다. 이 앱을 브라우저에서 웹 Teams나 앱 주소(https://gpchoi91.github.io/report-sorter/)로 열어 다시 받아 주세요.';

/** 내려받기 안내 상자 id(한 번에 하나만) */
export const DOWNLOAD_NOTE_ID = 'rs-download-note';
/** 안내 상자를 저절로 닫는 시간 */
const NOTE_MS = 20000;
/** 이 창에서 안내 상자를 이미 띄웠는지(세션마다 한 번, R4U-4) */
const SHOWN_KEY = 'rs-download-note-shown';
let noteTimer: ReturnType<typeof setTimeout> | undefined;
let shownHere = false;
let onKey: ((e: KeyboardEvent) => void) | undefined;

const alreadyShown = (): boolean => {
  if (shownHere) return true;
  try {
    return typeof sessionStorage !== 'undefined' && sessionStorage.getItem(SHOWN_KEY) === '1';
  } catch {
    return false;
  }
};
const markShown = (): void => {
  shownHere = true;
  try {
    if (typeof sessionStorage !== 'undefined') sessionStorage.setItem(SHOWN_KEY, '1');
  } catch {
    // 저장소를 못 쓰면 이 창에서만 기억
  }
};

/** 앱 뿌리 요소 표시(ReportSorter 뿌리 div에 붙임). 웹파트와 웹 앱이 같은 뿌리를 쓴다 */
export const APP_ROOT_ATTR = 'data-rs-app';

/**
 * 앱 테마 색 변수 값(R4U-4). 상자는 문서 끝(body)에 넣으므로 변수를 이어받지 못한다.
 * 앱 뿌리 요소(data-rs-app, 테마 변수가 걸린 곳)에서 먼저 읽는다: 단추가 바쁨으로 꺼져 포커스를 잃었거나
 * 대화 상자(앱 변수 밖 Fluent 레이어) 안에서 받아도 앱 테마 색이 되게(R5C-3·R5U-2).
 * 뿌리가 없으면 지금 포커스가 있는 요소에서, 그래도 못 읽으면 기본 밝은 색
 */
function themeVar(name: string, fallback: string): string {
  const active = document.activeElement;
  // 한 쪽에 앱이 둘 있으면 포커스가 든 앱의 뿌리를 먼저
  const own = active && typeof active.closest === 'function' ? active.closest(`[${APP_ROOT_ATTR}]`) : undefined;
  const from = [own, document.querySelector(`[${APP_ROOT_ATTR}]`), active];
  for (const el of from) {
    if (!el || el === document.body || typeof getComputedStyle !== 'function') continue;
    const v = getComputedStyle(el).getPropertyValue(name).trim();
    if (v) return v;
  }
  return fallback;
}

/** 대화 상자·패널이 열려 있는가(그때 누른 Esc는 그 창을 닫는 뜻이므로 안내를 닫지 않음) */
function dialogOpen(): boolean {
  const all = document.querySelectorAll('.ms-Dialog-main, .ms-Panel-main, [role="dialog"], [role="alertdialog"], [aria-modal="true"]');
  // 숨겨 둔 창(SharePoint·Teams 화면에 미리 넣어 둔 것 등)은 열린 것으로 보지 않음
  for (let i = 0; i < all.length; i++) if (!all[i].closest('[hidden], [aria-hidden="true"]')) return true;
  return false;
}

/** 시험용: '이미 띄움' 기억 지우기 */
export function resetDownloadNote(): void {
  shownHere = false;
  try {
    if (typeof sessionStorage !== 'undefined') sessionStorage.removeItem(SHOWN_KEY);
  } catch {
    // 무시
  }
}

/**
 * Teams 데스크톱 내려받기 안내를 화면 위쪽에 잠깐 띄운다(R3U-20). 어느 화면에서 내려받든 saveBlob 한 곳에서 띄우므로
 * 화면마다 안내를 따로 붙이지 않아도 된다. R4U-4:
 *  - 한 창(세션)에서 처음 한 번만 띄운다(여러 파일을 이어 받을 때 매번 같은 경고로 '실패'처럼 읽히지 않게). 닫거나 저절로 사라진 뒤에는 다시 안 띄움
 *  - 색은 앱 테마 변수(어두운 테마에서도 튀지 않게, themeVar)
 *  - 화면 위쪽 가운데(대화 상자·화면 아래 단추를 가리지 않게), 좁은 창에서는 폭에 맞춤
 *  - '닫기'는 누르기 쉬운 크기, Esc로도 닫힘(대화 상자가 열려 있으면 안내 안에서 누른 Esc만). 읽어 주기(status)는 처음 한 번만
 */
export function showDownloadNote(text: string = DOWNLOAD_HINT): void {
  if (typeof document === 'undefined' || !document.body) return;
  if (document.getElementById(DOWNLOAD_NOTE_ID) || alreadyShown()) return;
  markShown();
  const box = document.createElement('div');
  box.id = DOWNLOAD_NOTE_ID;
  box.setAttribute('role', 'status');
  box.setAttribute('aria-live', 'polite');
  const bg = themeVar('--rs-warn-soft', '#fff5db');
  const fg = themeVar('--rs-text', '#1f2430');
  const line = themeVar('--rs-border', '#c8c6c4');
  const card = themeVar('--rs-card', '#ffffff');
  box.style.cssText =
    'position:fixed;left:50%;top:12px;transform:translateX(-50%);z-index:1000001;max-width:min(420px,calc(100vw - 24px));' +
    'box-sizing:border-box;display:flex;gap:12px;align-items:center;padding:8px 8px 8px 12px;border-radius:8px;' +
    `background:${bg};color:${fg};border:1px solid ${line};` +
    'box-shadow:0 4px 12px rgba(0,0,0,.18);font-size:14px;line-height:1.45';
  const msg = document.createElement('span');
  msg.className = 'rs-download-note-text';
  const close = document.createElement('button');
  close.type = 'button';
  close.textContent = '닫기';
  close.setAttribute('aria-label', '내려받기 안내 닫기');
  close.style.cssText =
    `flex:none;min-height:32px;min-width:48px;padding:4px 12px;border:1px solid ${line};` +
    `background:${card};color:${fg};border-radius:6px;cursor:pointer;font-size:14px`;
  close.onclick = () => hideDownloadNote();
  box.appendChild(msg);
  box.appendChild(close);
  document.body.appendChild(box);
  // 넣은 뒤에 글을 써서 화면 읽기 프로그램이 한 번 읽게
  msg.textContent = `⬇️ ${text}`;
  // Esc: 안내 안에 포커스가 있으면 안내만 닫고(대화 상자로 넘기지 않음), 그 밖에서는 대화 상자·패널이 열려 있지 않을 때만 닫는다.
  // 대화 상자를 닫으려고 누른 Esc 한 번에 안내까지(또는 안내를 닫으려다 대화 상자까지) 함께 닫히지 않게(R5U-2)
  onKey = (e: KeyboardEvent): void => {
    if (e.key !== 'Escape') return;
    const active = document.activeElement;
    if (active && box.contains(active)) {
      e.stopPropagation();
      hideDownloadNote();
      return;
    }
    if (!dialogOpen()) hideDownloadNote();
  };
  document.addEventListener('keydown', onKey);
  noteTimer = setTimeout(hideDownloadNote, NOTE_MS);
}

/** 내려받기 안내 닫기 */
export function hideDownloadNote(): void {
  if (noteTimer) clearTimeout(noteTimer);
  noteTimer = undefined;
  if (typeof document === 'undefined') return;
  if (onKey) document.removeEventListener('keydown', onKey);
  onKey = undefined;
  const box = document.getElementById(DOWNLOAD_NOTE_ID);
  if (box) box.remove();
}

/**
 * 만든 파일을 내려받게 한다(브라우저 다운로드).
 * 내려받기가 막혔는지 알 수 없는 곳(Teams 데스크톱)이면 처음 한 번 화면 위쪽에 안내를 띄우고(R3U-20·R4U-4) 그 안내 글을 돌려준다(U-23).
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
