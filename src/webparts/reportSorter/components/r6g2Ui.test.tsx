/**
 * @jest-environment jsdom
 */
/**
 * 6회차 g2 화면 고침(동작 시험). 메일·이름은 지어낸 값이다.
 *  - R5C-3·R5U-2 내려받기 안내: 앱 뿌리(data-rs-app)의 테마 색, 대화 상자가 열려 있으면 Esc로 대화 상자를 닫을 때 안내는 그대로
 *  - R5U-10 학적변동 목록을 읽지 못해 빈 목록은 초록 성공이 아님, 단추 이름 '다시 시도'로 맞춤
 *  - R5U-12 ④·R5U-11 예전 모양 대표 비밀번호 고침 안내: 권하는 말은 흐린 둘째 줄, '판 기록' 대신 '버전 기록'
 */
import * as fs from 'fs';
import * as path from 'path';
import { APP_ROOT_ATTR, DOWNLOAD_NOTE_ID, hideDownloadNote, resetDownloadNote, saveBlob } from '../services/download';
import { LEGACY_PW_NOTE, legacyPwFailText } from '../services/primaryPassword';
import { legacyPwBar } from './M365Parts';
import { EMPTY_AFTER_READ_ERR } from './M365Enroll';

const src = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/', f), 'utf8');

afterEach(() => {
  hideDownloadNote();
  document.body.innerHTML = '';
  jest.restoreAllMocks();
});

describe('R5C-3·R5U-2 내려받기 안내 테마 색·Esc', () => {
  beforeEach(() => {
    resetDownloadNote();
    const u = URL as unknown as { createObjectURL?: unknown; revokeObjectURL?: unknown };
    u.createObjectURL = jest.fn(() => 'blob:x');
    u.revokeObjectURL = jest.fn();
    jest.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => undefined);
    jest.spyOn(window.navigator, 'userAgent', 'get').mockReturnValue('Mozilla/5.0 (Windows NT 10.0) Teams/24.1 Chrome/120');
  });

  it('앱 뿌리 요소에 data-rs-app이 붙어 있다(웹파트와 웹 앱이 같은 뿌리 ReportSorter를 씀)', () => {
    expect(APP_ROOT_ATTR).toBe('data-rs-app');
    expect(src('components/ReportSorter.tsx')).toMatch(/className=\{`\$\{styles\.app\}[^`]*`\} data-rs-app=""/);
    expect(fs.readFileSync(path.join(__dirname, '../../../../web/main.tsx'), 'utf8')).toContain('<ReportSorter');
  });

  it('대화 상자(앱 변수 밖) 안에서 받거나 단추가 꺼져 포커스를 잃어도 앱 뿌리의 어두운 테마 색을 쓴다', () => {
    const app = document.createElement('div');
    app.setAttribute(APP_ROOT_ATTR, '');
    app.style.setProperty('--rs-warn-soft', 'rgb(67, 54, 26)');
    app.style.setProperty('--rs-text', 'rgb(243, 244, 248)');
    document.body.appendChild(app);
    // Fluent 대화 상자는 body 끝 레이어에 있어 앱 변수를 이어받지 못한다
    const dlg = document.createElement('div');
    dlg.className = 'ms-Dialog-main';
    const b = document.createElement('button');
    dlg.appendChild(b);
    document.body.appendChild(dlg);
    b.focus();
    saveBlob(new Blob(['a']), 'pw.txt');
    const box = document.getElementById(DOWNLOAD_NOTE_ID)!;
    expect(box.style.background).toContain('rgb(67, 54, 26)');
    expect(box.style.color).toBe('rgb(243, 244, 248)');
  });

  it('대화 상자가 열린 채 누른 Esc(대화 상자를 닫는 뜻)로는 안내를 닫지 않고, 안내 안에서 누른 Esc는 안내만 닫는다', () => {
    const dlg = document.createElement('div');
    dlg.setAttribute('role', 'dialog');
    const inDlg = document.createElement('button');
    dlg.appendChild(inDlg);
    document.body.appendChild(dlg);
    saveBlob(new Blob(['a']), 'a.xlsx');
    inDlg.focus();
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeTruthy();
    // 안내의 닫기 단추에 포커스: Esc는 안내만 닫고 대화 상자(창 쪽 Esc 처리)로 넘기지 않는다
    const seen: string[] = [];
    const onWin = (): void => {
      seen.push('window');
    };
    window.addEventListener('keydown', onWin);
    const close = document.querySelector(`#${DOWNLOAD_NOTE_ID} button`) as HTMLButtonElement;
    close.focus();
    close.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    window.removeEventListener('keydown', onWin);
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
    expect(seen).toEqual([]);
  });

  it('대화 상자가 없으면 어디서 누른 Esc든 안내를 닫는다(예전과 같음)', () => {
    saveBlob(new Blob(['a']), 'a.xlsx');
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
  });
});

describe('R5U-10 학적변동 목록 읽기 실패 뒤 빈 목록', () => {
  it('초록 성공이 아니라 정보 막대, 단추 이름이 같다', () => {
    expect(EMPTY_AFTER_READ_ERR).toContain("'다시 시도'");
    const s = src('components/M365Enroll.tsx');
    expect(s).toContain('messageBarType={rowsErr ? MessageBarType.info : MessageBarType.success}');
    expect(s).toContain('rowsFailed ? EMPTY_AFTER_READ_ERR');
    // 반 그룹 회원 읽기 실패 막대의 단추도 '다시 시도'(아래 빈 할 일 안내가 가리키는 이름)
    expect(s).not.toMatch(/text="다시 확인"/);
  });
});

describe("R5U-12 ④·R5U-11 예전 모양 대표 비밀번호 고침 안내", () => {
  it('권하는 말은 초록 한 줄 속이 아니라 흐린 둘째 줄', () => {
    const b = legacyPwBar({});
    expect(b.level).toBe('ok');
    expect(b.text).toBe('대표 비밀번호를 새 모양으로 다시 저장했습니다.');
    expect(b.sub).toContain('바꾸는 것을 권합니다');
    const c = legacyPwBar({ converted: true });
    expect(c.text).toContain('새 모양으로 다시 저장했습니다');
    expect(c.sub).toContain('버전 기록');
    expect(legacyPwBar({ converted: true, inRecycleBin: true }).level).toBe('warn');
    expect(legacyPwBar(undefined).sub).toBeTruthy();
  });
  it("'판 기록' 대신 '버전 기록'", () => {
    expect(LEGACY_PW_NOTE).toContain('버전 기록');
    expect(LEGACY_PW_NOTE).not.toContain('판 기록');
    expect(legacyPwFailText(new Error('x'))).toContain('예전 버전 기록');
    expect(src('services/myClassStore.ts')).not.toMatch(/판 정보를 받지 못해/);
  });
});
