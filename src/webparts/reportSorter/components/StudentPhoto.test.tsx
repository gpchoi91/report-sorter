/**
 * @jest-environment jsdom
 */
/**
 * 사진 3회차 R4: 목록을 다시 읽었는데 일시 오류로 같은 항목이 돌아와도
 * 사진 칸이 빈 칸으로 남지 않는다. 사진 파일은 만들지 않고 몇 바이트짜리 지어낸 배열만 쓴다. 학번·이름은 지어낸 값이다.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { PhotoCell, PhotoContext, usePhotoCtx } from './StudentPhoto';
import { PHOTO_LIST_TTL, clearPhotoCache } from '../services/studentPhotos';
import { checkGraphUrl, childPage } from '../services/graphRule.testkit';
import { currentSchoolYear } from '../services/classify';
import { IAppData } from '../services/config';
import { Graph } from '../services/graph';

// React 18.3은 React.act를 쓴다(타입에는 아직 없어 test-utils 것으로 대신)
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

const TINY = new Uint8Array([1, 2, 3, 4]).buffer;

function Harness(props: { graph: Graph; data: IAppData }): React.ReactElement {
  const ctx = usePhotoCtx(props.graph, props.data);
  if (!ctx) return <span />;
  return (
    <PhotoContext.Provider value={ctx}>
      <table>
        <tbody>
          <tr>
            <PhotoCell id="10101" name="가나다" />
          </tr>
        </tbody>
      </table>
    </PhotoContext.Provider>
  );
}

const flush = async (): Promise<void> => {
  for (let i = 0; i < 10; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};

describe('사진 3회차 R4', () => {
  let root: Root | undefined;
  let host: HTMLElement;
  const g = globalThis as unknown as { fetch?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
  const keepFetch = g.fetch;
  const keepCreate = URL.createObjectURL;
  const keepRevoke = URL.revokeObjectURL;
  beforeEach(() => {
    g.IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
    URL.createObjectURL = () => 'blob:photo';
    URL.revokeObjectURL = () => undefined;
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    host.remove();
    g.fetch = keepFetch;
    URL.createObjectURL = keepCreate;
    URL.revokeObjectURL = keepRevoke;
    clearPhotoCache();
    jest.restoreAllMocks();
  });

  it('처음에 받지 못한 사진은, 목록을 다시 읽다 일시 오류로 같은 항목이 돌아와도 한 번 다시 받아 보인다', async () => {
    const year = currentSchoolYear(new Date());
    let clock = 5e9;
    jest.spyOn(Date, 'now').mockImplementation(() => clock);
    // 미리 보기 주소는 늘 막힌다(원본으로 대신)
    const fetchMock = jest.fn(async () => {
      throw new TypeError('Failed to fetch');
    });
    g.fetch = fetchMock;
    const listCalls: string[] = [];
    let contentCalls = 0;
    let down = false;
    const fail = (status: number): Error => Object.assign(new Error(`${status}`), { status });
    const graph = {
      getItemByPath: async () => {
        listCalls.push('path');
        if (down) throw fail(503);
        return { id: 'F', name: String(year), folder: { childCount: 1 } };
      },
      call: async (m: string, u: string) => {
        if (/\/children/.test(u)) {
          listCalls.push('children');
          return childPage(u, [{ id: 'I1', name: '10101.jpg', file: {} }]);
        }
        checkGraphUrl(u);
        if (/\/thumbnails$/.test(u)) return { value: [{ small: { url: 'https://thumb.example.com/s' } }] };
        if (/\/content$/.test(u)) {
          contentCalls++;
          if (contentCalls === 1) throw fail(503);
          return TINY;
        }
        throw fail(404);
      }
    } as unknown as Graph;
    const data = {
      rosterDriveId: 'D',
      settings: { newYear: { history: [{ year, parts: ['학생 명단'], status: 'done', at: `${year}-02-20` }] } },
      students: [{ grade: 1, cls: 1, num: 1, name: '가나다' }]
    } as unknown as IAppData;
    root = createRoot(host);
    act(() => {
      root!.render(<Harness graph={graph} data={data} />);
    });
    await flush();
    expect(host.querySelector('img')).toBeNull();
    expect(contentCalls).toBe(1);
    // 시간이 흘러 창으로 돌아와 목록을 다시 읽는데 일시 오류가 난다
    clock += PHOTO_LIST_TTL;
    down = true;
    act(() => {
      window.dispatchEvent(new Event('focus'));
    });
    await flush();
    expect(listCalls).toEqual(['path', 'children', 'path']);
    expect(host.querySelector('img')).not.toBeNull();
    // 요청이 몰리지 않는다: 미리 보기도 원본도 두 번(처음·다시)
    expect(fetchMock).toHaveBeenCalledTimes(2);
    expect(contentCalls).toBe(2);
    await flush();
    expect(contentCalls).toBe(2);
  });
});
