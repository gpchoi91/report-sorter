/**
 * @jest-environment jsdom
 */
/**
 * 4회차 g2 화면 고침(동작 시험). 이름·메일·주소는 지어낸 값이다.
 *  - R3U-20 Teams 데스크톱 내려받기 안내는 공용 saveBlob 한 곳에서 띄운다(모든 내려받기 화면)
 *  - R3U-19 연수 바로 가기·첨부의 열 수 없는 주소는 채팅·회람과 같은 BlockedLink
 *  - R3F-15 지난 학년도 반 파일 안내
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { DOWNLOAD_HINT, DOWNLOAD_NOTE_ID, hideDownloadNote, resetDownloadNote, saveBlob } from '../services/download';
import { TrainingLinks } from './TrainingView';
import { BAD_LINK_NOTE } from './BlockedLink';
import { PAST_CLASS_FILES_NOTE } from './AdminMyClass';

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

describe('R3U-20 내려받기 안내는 공용 saveBlob에서', () => {
  const ua = (s: string): void => {
    jest.spyOn(window.navigator, 'userAgent', 'get').mockReturnValue(s);
  };
  beforeEach(() => {
    resetDownloadNote();
    const u = URL as unknown as { createObjectURL?: unknown; revokeObjectURL?: unknown };
    u.createObjectURL = jest.fn(() => 'blob:x');
    u.revokeObjectURL = jest.fn();
    jest.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => undefined);
  });
  it('Teams 데스크톱이면 화면 아래 안내(읽어 주기·닫기 단추)를 띄우고 글을 돌려준다', () => {
    ua('Mozilla/5.0 (Windows NT 10.0) Teams/24.1 Chrome/120');
    expect(saveBlob(new Blob(['a']), 'a.xlsx')).toBe(DOWNLOAD_HINT);
    const box = document.getElementById(DOWNLOAD_NOTE_ID)!;
    expect(box).toBeTruthy();
    expect(box.getAttribute('role')).toBe('status');
    expect(box.textContent).toContain(DOWNLOAD_HINT);
    // 두 번 받아도 안내는 하나
    saveBlob(new Blob(['b']), 'b.xlsx');
    expect(document.querySelectorAll(`#${DOWNLOAD_NOTE_ID}`).length).toBe(1);
    box.querySelector<HTMLButtonElement>('button[aria-label="내려받기 안내 닫기"]')!.click(); // 앞에 '주소 복사' 단추가 있음(R10U-2)
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
  });
  it('결과 막대에 직접 붙이는 화면(note: false)은 안내 상자를 띄우지 않는다', () => {
    ua('Mozilla/5.0 (Windows NT 10.0) Teams/24.1 Chrome/120');
    expect(saveBlob(new Blob(['a']), 'a.zip', { note: false })).toBe(DOWNLOAD_HINT);
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
  });
  it('브라우저면 안내 없음', () => {
    ua('Mozilla/5.0 (Windows NT 10.0) Chrome/120 Safari/537.36');
    expect(saveBlob(new Blob(['a']), 'a.xlsx')).toBeUndefined();
    expect(document.getElementById(DOWNLOAD_NOTE_ID)).toBeNull();
  });
});

describe('R3U-19 연수 바로 가기·첨부의 열 수 없는 주소', () => {
  it('링크 대신 흐린 글(채팅·회람과 같은 글), 열 수 있는 주소는 링크', () => {
    const el = render(
      <TrainingLinks
        t={{
          link: 'ftp://insecure.example/a',
          files: [
            { name: '안내.pdf', url: 'file://share/a.pdf', size: 10 },
            { name: '양식.hwp', url: 'https://example.sharepoint.com/a.hwp', size: 10 }
          ]
        }}
      />
    );
    const links = Array.from(el.querySelectorAll('a'));
    expect(links.length).toBe(1);
    expect(links[0].textContent).toContain('양식.hwp');
    expect(el.textContent).toContain(`🔗 연수 바로 가기 (${BAD_LINK_NOTE})`);
    expect(el.textContent).toContain('📎 안내.pdf');
    expect(el.textContent).not.toContain('주소 형식이 올바르지 않아');
  });
});

describe('R3F-15 지난 학년도 반 파일', () => {
  it('관리자만 본다는 것과 지난해 담임에게 열어 줄 방법을 말한다', () => {
    expect(PAST_CLASS_FILES_NOTE).toContain('관리자만 열 수 있습니다');
    expect(PAST_CLASS_FILES_NOTE).toContain('액세스 관리');
  });
});
