/**
 * @jest-environment jsdom
 */
/**
 * 5회차 g2 화면 고침(동작 시험). 이름·메일은 지어낸 값이다.
 *  - R4U-4 내려받기 안내: 한 창에서 처음 한 번만, 위쪽, 테마 색, 큰 닫기 단추, Esc로 닫기
 *  - R4F-12 보류된 연수 확인: 선생님 화면에 '확인 보류'(끝난 것처럼 보이지 않게)
 *  - R4U-5 선생님 설정 파일 지난 버전 지우기: 확인 문구(모든 선생님·되돌릴 수 없음·권한 창은 웹 버전만), 결과 색
 *  - R4U-17 1:1 대화 권한 오류: 선생님용 한 줄 + 접은 관리자용 설명, 영어 원문 없음
 *  - R4U-16 관리센터 기록 판정 보류: 누가 무엇을 하는지
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { DOWNLOAD_NOTE_ID, hideDownloadNote, resetDownloadNote, saveBlob } from '../services/download';
import { HELD_MINE_NOTE, HOLD_ICON, StatusChip, heldForMe } from './TrainingParts';
import { ErrLines, deleteErr, errText } from './DirectChatView';
import { USER_VERSIONS_BUTTON, userVersionsAsk, userVersionsResultText } from '../services/savedMsgs';
import { HISTORY_HOLD_NOTE, HISTORY_HOLD_ROLLBACK } from '../services/m365CenterPlan';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

let root: Root | undefined;
let host: HTMLDivElement | undefined;
afterEach(() => {
  if (root) act(() => root!.unmount());
  if (host) host.remove();
  root = undefined;
  host = undefined;
  hideDownloadNote();
  jest.restoreAllMocks();
});
const render = (el: React.ReactElement): HTMLDivElement => {
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  act(() => root!.render(el));
  return host;
};

describe('R4U-4 내려받기 안내는 한 창에서 처음 한 번만', () => {
  beforeEach(() => {
    resetDownloadNote();
    const u = URL as unknown as { createObjectURL?: unknown; revokeObjectURL?: unknown };
    u.createObjectURL = jest.fn(() => 'blob:x');
    u.revokeObjectURL = jest.fn();
    jest.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => undefined);
    jest.spyOn(window.navigator, 'userAgent', 'get').mockReturnValue('Mozilla/5.0 (Windows NT 10.0) Teams/24.1 Chrome/120');
  });
  it('두 번째 내려받기부터는 상자를 띄우지 않는다(닫은 뒤에도)', () => {
    saveBlob(new Blob(['a']), 'a.xlsx');
    const box = document.getElementById(DOWNLOAD_NOTE_ID)!;
    expect(box).toBeTruthy();
    // 화면 아래 단추를 가리지 않게 위쪽
    expect(box.style.top).toBe('12px');
    expect(box.style.bottom).toBe('');
    box.querySelector<HTMLButtonElement>('button[aria-label="내려받기 안내 닫기"]')!.click(); // 앞에 '주소 복사' 단추가 있음(R10U-2)
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
    saveBlob(new Blob(['b']), 'b.xlsx');
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
  });
  it('Esc로 닫히고, 닫기 단추는 누르기 쉬운 크기', () => {
    saveBlob(new Blob(['a']), 'a.xlsx');
    const btn = document.querySelector(`#${DOWNLOAD_NOTE_ID} button`) as HTMLButtonElement;
    expect(btn.style.minHeight).toBe('32px');
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
  });
  it('테마 색 변수를 단추 쪽에서 읽어 쓴다(어두운 테마에서 밝게 튀지 않게)', () => {
    const app = document.createElement('div');
    const b = document.createElement('button');
    // 실제 브라우저에서는 앱 화면(.app)의 변수를 이어받는다. jsdom은 사용자 정의 속성을 이어받지 않아 단추에 직접 둠
    b.style.setProperty('--rs-warn-soft', 'rgb(67, 54, 26)');
    app.appendChild(b);
    document.body.appendChild(app);
    b.focus();
    saveBlob(new Blob(['a']), 'a.xlsx');
    expect(document.getElementById(DOWNLOAD_NOTE_ID)!.style.background).toContain('rgb(67, 54, 26)');
    app.remove();
  });
});

describe('R4F-12 보류된 연수 확인은 선생님 화면에 확인 보류', () => {
  it('제출 칸이 끝난 것처럼 보이지 않고 확인 보류로', () => {
    const s = { reviewFlags: { 'me@x': 'hold' as const } };
    expect(heldForMe(s, 'Me@X', 'submitted')).toBe(true);
    expect(heldForMe(s, 'me@x', 'ok')).toBe(false);
    expect(heldForMe({}, 'me@x', 'submitted')).toBe(false);
    const el = render(<StatusChip st="submitted" required={true} held={true} />);
    expect(el.textContent).toContain(`${HOLD_ICON} 제출 · 확인 보류`);
    expect(el.textContent).not.toContain('✔');
    expect(HELD_MINE_NOTE).toContain('기다려 주세요');
  });
});

describe('R4U-5·R4U-8 선생님 설정 파일 지난 버전 지우기', () => {
  it('확인 문구: 모든 선생님 파일·되돌릴 수 없음, 권한 창 문장은 웹 버전만, 판 대신 버전', () => {
    const web = userVersionsAsk(true);
    expect(web).toContain('모든 선생님 설정 파일');
    expect(web).toContain('되살릴 수 없습니다');
    expect(web).toContain('Microsoft 권한 확인 창');
    expect(userVersionsAsk(false)).not.toContain('Microsoft 권한 확인 창');
    expect(web).not.toMatch(/지난 판/);
    expect(USER_VERSIONS_BUTTON).toBe('선생님 설정 파일 지난 버전 지우기');
  });
  it('결과: 일부 못 지움은 노랑(warn)', () => {
    expect(userVersionsResultText({ done: 5, none: 1, manual: ['a.json'] }).level).toBe('warn');
    expect(userVersionsResultText({ done: 0, none: 0, manual: ['a.json'] }).level).toBe('err');
  });
});

describe('R4U-17 1:1 대화 권한 오류', () => {
  it('선생님에게는 한 줄, 관리자 설명은 접어 두고 영어 원문은 붙이지 않는다', () => {
    const e = Object.assign(new Error('Forbidden: Missing scope Chat.Read'), { status: 403 });
    const t = errText(e);
    expect(t).not.toContain('Forbidden');
    const el = render(<ErrLines text={t} />);
    expect(el.textContent).toContain('대화 내용을 읽을 권한이 아직 없습니다. 관리자에게 알려 주세요.');
    const d = el.querySelector('details')!;
    expect(d.querySelector('summary')!.textContent).toBe('관리자용 자세히');
    expect(d.textContent).toContain('Chat.Read');
    expect(deleteErr(e)).not.toContain('Forbidden');
  });
});

describe('R4U-16 관리센터 기록 판정 보류 안내', () => {
  it('보호 전에는 기본 관리자가, 읽기 실패면 잠시 뒤 다시 열기', () => {
    for (const t of [HISTORY_HOLD_NOTE, HISTORY_HOLD_ROLLBACK]) {
      expect(t).toContain("기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'");
      expect(t).toContain('잠시 뒤 이 화면을 다시 열');
    }
  });
});
