/**
 * @jest-environment jsdom
 */
/**
 * 사진 3회차 R4: 미리 보기 주소가 낡아 목록을 다시 읽었는데 일시 오류로 같은 항목이 돌아와도
 * 사진 칸이 빈 칸으로 남지 않는다. 사진 파일은 만들지 않고 몇 바이트짜리 지어낸 배열만 쓴다. 학번·이름은 지어낸 값이다.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { PhotoCell, PhotoContext, usePhotoCtx } from './StudentPhoto';
import { PHOTO_REFRESH_GAP, clearPhotoCache, loadPhotoIndex } from '../services/studentPhotos';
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

  it('미리 보기 주소가 낡고 목록 다시 읽기가 일시 오류여도 원본으로 한 번 다시 받아 사진이 보인다', async () => {
    const year = currentSchoolYear(new Date());
    let clock = 5e9;
    jest.spyOn(Date, 'now').mockImplementation(() => clock);
    // 미리 보기 주소는 기한이 지나 늘 실패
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
          return { value: [{ id: 'I1', name: '10101.jpg', file: {}, thumbnails: [{ small: { url: 'https://thumb.example.com/s' } }] }] };
        }
        if (/\/content$/.test(u)) {
          contentCalls++;
          return TINY;
        }
        throw fail(404);
      }
    } as unknown as Graph;
    // 목록은 앞서 읽어 두었다(미리 보기 주소가 들어 있음)
    await loadPhotoIndex(graph, 'D', year, clock);
    // 시간이 흘러 미리 보기 주소의 기한이 지났고, 그 사이 목록 읽기에 일시 오류가 난다
    clock += 2 * PHOTO_REFRESH_GAP;
    down = true;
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
    // 목록을 다시 읽으러 갔고(일시 오류), 같은 사진 항목으로 원본을 한 번 받아 사진이 보인다
    expect(listCalls.filter((c) => c === 'path').length).toBe(2);
    expect(host.querySelector('img')).not.toBeNull();
    expect(contentCalls).toBe(1);
    // 요청이 몰리지 않는다: 미리 보기는 두 번(처음·다시 받아 보기), 원본은 한 번
    expect(fetchMock).toHaveBeenCalledTimes(2);
    await flush();
    expect(fetchMock).toHaveBeenCalledTimes(2);
    expect(contentCalls).toBe(1);
  });
});
