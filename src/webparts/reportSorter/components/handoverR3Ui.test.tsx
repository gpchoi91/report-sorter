/**
 * @jest-environment jsdom
 */
/**
 * 3회차 인수인계 정리: 연수 바로 가기·첨부의 막힌 주소 모양(BlockedLink)과 대표 비밀번호 바꾼 뒤 알림 글을 실제로 확인한다.
 * 주소·파일 이름은 모두 지어낸 것이다.
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TrainingLinks } from './TrainingView';
import { BAD_LINK_NOTE } from './BlockedLink';
import { LEGACY_PW_NOTE, LEGACY_PW_RECYCLE_NOTE, legacyPwNote } from '../services/primaryPassword';

// React 18.3은 React.act를 쓴다(타입에는 아직 없어 test-utils 것으로 대신)
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

let root: Root | undefined;
let host: HTMLElement;
const g = globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean };

beforeEach(() => {
  g.IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
});
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  host.remove();
});

function draw(el: React.ReactElement): void {
  act(() => {
    root = createRoot(host);
    root.render(el);
  });
}

describe('TrainingLinks: 연수 바로 가기·첨부 (BlockedLink)', () => {
  test('웹 주소는 눌러 여는 링크', () => {
    draw(<TrainingLinks t={{ link: 'https://example.com/training', files: [{ name: '안내.pdf', url: 'https://example.com/a.pdf', size: 2048 }] }} />);
    const links = host.querySelectorAll('a');
    expect(links.length).toBe(2);
    expect(links[0].getAttribute('href')).toBe('https://example.com/training');
    // 12회차 g3: ExternalLink(Teams 안은 app.openLink)라 rel은 noopener noreferrer
    expect(links[0].getAttribute('rel')).toBe('noopener noreferrer');
    expect(host.textContent).toContain('연수 바로 가기');
    expect(host.textContent).toContain('안내.pdf');
    expect(host.textContent).not.toContain(BAD_LINK_NOTE);
  });

  test('열 수 없는 주소(javascript:·data:)는 링크 없이 흐린 글과 안내', () => {
    // eslint-disable-next-line no-script-url
    draw(<TrainingLinks t={{ link: 'javascript:alert(1)', files: [{ name: '숨은.pdf', url: 'data:text/html,x', size: 10 }] }} />);
    expect(host.querySelectorAll('a').length).toBe(0);
    expect(host.textContent).toContain('연수 바로 가기');
    expect(host.textContent).toContain('숨은.pdf');
    expect((host.textContent || '').split(BAD_LINK_NOTE).length - 1).toBe(2);
  });

  test('바로 가기·첨부가 없으면 아무것도 그리지 않음', () => {
    draw(<TrainingLinks t={{ files: [] }} />);
    expect(host.textContent).toBe('');
    expect(host.querySelector('div')).toBeNull();
  });
});

describe('legacyPwNote: 대표 비밀번호 새 모양으로 바꾼 뒤 알림', () => {
  test('바꾸지 않았으면 빈 글', () => {
    expect(legacyPwNote(undefined)).toBe('');
    expect(legacyPwNote({})).toBe('');
  });
  test('바꿨으면 안내, 휴지통에 남았으면 비우는 방법까지', () => {
    expect(legacyPwNote({ converted: true })).toBe(LEGACY_PW_NOTE);
    const r = legacyPwNote({ converted: true, inRecycleBin: true });
    expect(r).toContain(LEGACY_PW_RECYCLE_NOTE);
    expect(r).toContain('두 번째 단계 휴지통');
  });
  test('학생 계정 화면은 저장 결과로 이 안내를 띄움', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/AdminStudentAccounts.tsx'), 'utf8');
    // 4회차(R3F-17·R3U-13): 휴지통에 남으면 노랑 '남은 일' 막대(pwSavedBar, 바꾸기 결과 막대와 따로)
    expect(src).toMatch(/pwSavedBar\('대표 비밀번호를 저장했습니다\.', r\)/);
    const tv = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/TrainingView.tsx'), 'utf8');
    expect(tv).toContain('<TrainingLinks t={t} />');
  });
});
