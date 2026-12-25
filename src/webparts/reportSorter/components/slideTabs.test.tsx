import * as React from 'react';
import { act } from 'react-dom/test-utils';
import { createRoot } from 'react-dom/client';
import { SlideTabs, TAB_FADE, fadeSides, slideTo } from './SlideTabs';
import styles from './ReportSorter.module.scss';

describe('휴대폰에서 옆으로 미는 탭', () => {
  it('흐린 쪽: 처음은 오른쪽만, 가운데는 양쪽, 끝은 왼쪽만, 다 보이면 없음', () => {
    expect(fadeSides(0, 370, 1000)).toBe('r');
    expect(fadeSides(200, 370, 1000)).toBe('lr');
    expect(fadeSides(630, 370, 1000)).toBe('l');
    expect(fadeSides(0, 370, 370)).toBe('');
    // 소수 자리로 조금 모자라도 끝으로 봄
    expect(fadeSides(628.6, 370, 1000)).toBe('l');
  });

  it('고른 탭이 가려졌거나 흐린 자리에 걸리면 흐린 폭 바깥으로 옮김', () => {
    // 다 보이는 줄은 그대로
    expect(slideTo(0, 370, 370, 300, 400)).toBeUndefined();
    // 처음 자리의 첫 탭은 그대로
    expect(slideTo(0, 370, 1000, 7, 120)).toBeUndefined();
    // 오른쪽 흐린 자리에 걸침
    expect(slideTo(0, 370, 1000, 240, 350)).toBe(240 - TAB_FADE - 8);
    // 왼쪽으로 가려짐
    expect(slideTo(500, 370, 1000, -100, 10)).toBe(500 - 100 - TAB_FADE - 8);
    // 맨 끝 탭은 끝까지만
    expect(slideTo(0, 370, 1000, 890, 990)).toBe(630);
    // 끝에서는 오른쪽 흐림이 없으니 끝 탭 그대로
    expect(slideTo(630, 370, 1000, 260, 364)).toBeUndefined();
  });

  it('SlideTabs: 가려진 쪽에만 흐림 클래스, 밀면 바뀜', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);
    const root = createRoot(host);
    act(() => {
      root.render(
        <SlideTabs className="x" selected="a" label="탭">
          <button type="button" role="tab" aria-selected>
            가
          </button>
        </SlideTabs>
      );
    });
    const el = host.querySelector('[role="tablist"]') as HTMLElement;
    expect(el.getAttribute('aria-label')).toBe('탭');
    Object.defineProperty(el, 'clientWidth', { value: 300 });
    Object.defineProperty(el, 'scrollWidth', { value: 800 });
    const at = (x: number): string[] => {
      el.scrollLeft = x;
      act(() => {
        el.dispatchEvent(new Event('scroll'));
      });
      return [styles.fadeL, styles.fadeR].filter((c) => el.classList.contains(c));
    };
    expect(at(0)).toEqual([styles.fadeR]);
    expect(at(100)).toEqual([styles.fadeL, styles.fadeR]);
    expect(at(500)).toEqual([styles.fadeL]);
    act(() => root.unmount());
    host.remove();
  });
});
