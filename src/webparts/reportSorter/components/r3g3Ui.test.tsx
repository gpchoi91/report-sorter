/**
 * @jest-environment jsdom
 */
/**
 * 3회차 g3 화면 고침(동작 시험, 소스 글자를 읽지 않음). 이름·메일은 지어낸 값이다.
 *  - R2U-5 연수증 zip: Teams 데스크톱 안내가 붙어도 성공 막대 글
 *  - R2U-6 학생 정보 엑셀: 첫 줄은 '내려받기를 시작했습니다', 안내가 있어도 성공 색
 *  - R2U-7 '다시 확인 필요'는 노란 글·현황표와 같은 기호
 *  - R2U-8 본인 연수증은 눌리지 않는 단추 대신 보이는 글
 *  - R2U-17 같은 파일·못 읽은 폴더 안내 글
 *  - R2C-3 담임 명단을 못 읽었거나 비었거나 지난 명단이면 반 파일 권한을 맞추지 않음
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { MessageBarType } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { HOLD_ICON, RECHECK_ICON, ReviewFlagNote, SELF_REVIEW_NOTE, holdNoteText, nameOnlyText, zipDoneText } from './TrainingManage';
import { exportDoneMsg } from './StudentExport';
import { dropSkippedNotice, dupFilesNotice } from './UploadView';
import { classLockViewers } from './AdminMyClass';
import { DOWNLOAD_HINT } from '../services/download';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

let root: Root | undefined;
let host: HTMLDivElement | undefined;
afterEach(() => {
  if (root) act(() => root!.unmount());
  if (host) host.remove();
  root = undefined;
  host = undefined;
});
const render = (el: React.ReactElement): HTMLDivElement => {
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  act(() => root!.render(el));
  return host;
};

describe('R2U-7 확인 표시 꼬리표', () => {
  it("'다시 확인 필요'는 노란 글이고 현황표 칸·범례와 같은 기호", () => {
    const el = render(<ReviewFlagNote flag="recheck" st="submitted" />);
    const div = el.querySelector('div')!;
    expect(div.className).toBe(styles.trWarnText);
    expect(div.className).not.toBe(styles.badText);
    expect(div.textContent).toBe(`${RECHECK_ICON} 다시 확인 필요`);
  });
  it('예전 담당자·보호 전·판정 보류는 회색 안내, 상태가 맞지 않으면 아무것도 없음', () => {
    expect(render(<ReviewFlagNote flag="past" st="ok" />).textContent).toBe('예전 담당자가 확인함');
    act(() => root!.unmount());
    root = undefined;
    expect(render(<ReviewFlagNote flag="before" st="ok" />).textContent).toContain('명단 보호 전');
    act(() => root!.unmount());
    root = undefined;
    // 확인 보류는 확인 완료로 세지 않아 '제출' 칸에 보인다(R3C-1)
    expect(render(<ReviewFlagNote flag="hold" st="submitted" />).textContent).toBe(`${HOLD_ICON} 확인 보류: 담당자 명단 확인 전이라 판정을 미룸`);
    act(() => root!.unmount());
    root = undefined;
    expect(render(<ReviewFlagNote flag="early" st="submitted" />).textContent).toContain(`${RECHECK_ICON} 다시 확인 필요 (명단 보호 전 표시`);
    act(() => root!.unmount());
    root = undefined;
    expect(render(<ReviewFlagNote flag="recheck" st="ok" />).textContent).toBe('');
  });
  it('R3U-11 확인 보류 안내는 누가 무엇을 하면 풀리는지 상태마다 다르게 말한다', () => {
    expect(holdNoteText(2, 'absent')).toContain("기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'");
    expect(holdNoteText(2, 'untrusted')).toContain('명단 옮기기 확인');
    expect(holdNoteText(2, 'error')).toContain('잠깐 읽지 못했');
    expect(holdNoteText(2, 'error')).not.toContain('명단 옮기기 확인');
    expect(holdNoteText(2, 'record')).toContain('잠시 뒤 이 화면을 다시 열어');
    expect(holdNoteText(2, 'absent')).toContain('확인 완료로 세지 않았습니다');
  });
  it('R3U-4 이름만 적힌 담당자는 이 화면의 담당자 변경으로 안내', () => {
    const t = nameOnlyText(['가']);
    expect(t).toContain("'👥 담당자 변경'");
    expect(t).not.toContain('관리 › 담당자·권한');
  });
});

describe('R2U-5·R2U-6 내려받기 결과', () => {
  it('zip: Teams 데스크톱 안내가 붙어도 시작했다는 글', () => {
    expect(zipDoneText(3)).toBe('연수증 3개를 zip으로 묶어 내려받기를 시작했습니다.');
    expect(zipDoneText(3, DOWNLOAD_HINT)).toContain(DOWNLOAD_HINT);
  });
  it('엑셀: 첫 줄은 시작했다는 글, Teams 안내만 있으면 성공 색, 알릴 것이 있으면 노랑', () => {
    const a = exportDoneMsg('학생.xlsx', 30, DOWNLOAD_HINT, []);
    expect(a.type).toBe(MessageBarType.success);
    expect(a.lines).toEqual(["'학생.xlsx' 파일 내려받기를 시작했습니다(30명).", DOWNLOAD_HINT]);
    expect(exportDoneMsg('학생.xlsx', 30, undefined, ['확인할 것']).type).toBe(MessageBarType.warning);
  });
});

describe('R2U-8·R2U-17 안내 글', () => {
  it('본인 연수증 안내', () => {
    expect(SELF_REVIEW_NOTE).toContain('본인 연수증');
  });
  it('같은 파일·못 읽은 폴더 안내(3개까지 이름, 나머지는 등)', () => {
    expect(dupFilesNotice(['a', 'b', 'c', 'd'])).toBe('이미 넣은 파일과 같은 파일 4개는 한 번만 넣었습니다: a, b, c 등');
    expect(dropSkippedNotice(['x'])).toContain('1개는 빼고 넣었습니다: x.');
  });
});

describe('R2C-3 담임 명단으로 반 파일을 맞춰도 되는지', () => {
  const hr = [{ grade: 1, cls: 1, teacherName: '가', teacherEmail: 'ga@x' }];
  it('명단을 못 읽었거나 비었거나 지난 학년도 명단이면 맞추지 않는다', () => {
    expect(classLockViewers({ homerooms: hr, rosterError: '못 읽음' }, false, [])).toBeUndefined();
    expect(classLockViewers({ homerooms: [], rosterError: undefined }, false, [])).toBeUndefined();
    expect(classLockViewers({ homerooms: hr, rosterError: undefined }, true, [])).toBeUndefined();
  });
  it('명단이 있으면 그 반 담임', () => {
    const v = classLockViewers({ homerooms: hr, rosterError: undefined }, false, [])!;
    expect(v(1, 1)).toEqual(['ga@x']);
    expect(v(1, 2)).toBeUndefined();
  });
});
