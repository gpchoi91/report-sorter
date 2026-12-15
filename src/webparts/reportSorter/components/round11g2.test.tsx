/**
 * @jest-environment jsdom
 */
/**
 * 11회차 g2 화면 시험(R11U-2): '파일 다시 읽기' 뒤 열린 창의 학생이 바뀌었거나 없어졌을 때 알림.
 * 이름은 모두 지어낸 값
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { ReopenNote } from './MyClassView';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

let root: Root | undefined;
let host: HTMLElement;
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
  // 노란 MessageBar는 화면 읽기 프로그램 알림 때문에 글을 한 박자 늦게 그린다(DelayedRender)
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 20));
  });
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
});

describe('R11U-2 열린 창의 학생 다시 찾기 알림', () => {
  it('찾지 못하면 빨간 알림(창을 닫고 다시 고르기)', async () => {
    await mount(<ReopenNote gone name="가상학생" />);
    expect(host.textContent).toContain('다시 읽은 학생 정보에서 이 학생을 찾지 못했습니다');
    expect(host.textContent).toContain('이 창을 닫고 표에서 학생을 다시 골라 주세요');
  });
  it('이름이 바뀌었으면 노란 알림에 옛 이름과 새 이름', async () => {
    await mount(<ReopenNote renamedFrom="옛가상" name="새가상" />);
    expect(host.textContent).toContain("이름이 '옛가상'에서 '새가상'(으)로 바뀌었습니다");
    expect(host.textContent).toContain('새 이름으로 저장되니');
  });
  it('그대로면 아무것도 안 보임', async () => {
    await mount(<ReopenNote name="가상학생" />);
    expect(host.textContent).toBe('');
  });
});
