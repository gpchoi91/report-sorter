jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from './graph';
import { checkGraphUrl } from './graphRule.testkit';
import { StoreConflictError } from './store';
import { demoDouble } from './ttDemo';
import { emptyDraft } from './ttMake';
import { TtStore } from './ttStore';

Object.assign(globalThis, { TextEncoder: TE, TextDecoder: TD });

/** 실제 Graph 클래스에 가짜 서버를 물린다: 나가는 주소를 그대로 보고, SharePoint가 받지 않는 꼴이면 400 */
function fake(): { g: Graph; calls: string[]; files: { [path: string]: { id: string; eTag: string; text: string } } } {
  const files: { [path: string]: { id: string; eTag: string; text: string } } = {};
  const calls: string[] = [];
  let n = 0;
  const g = new Graph({ getToken: async () => 'x' });
  (g as unknown as { call: unknown }).call = async (m: string, u: string, body?: ArrayBuffer, headers?: { [k: string]: string }): Promise<unknown> => {
    calls.push(`${m} ${decodeURIComponent(u)}`);
    checkGraphUrl(u);
    if (u.indexOf('/me/drive?') === 0) return { id: 'D' };
    const path = /root:([^:?]+)/.exec(decodeURIComponent(u));
    const id = /\/items\/([^/?]+)/.exec(u);
    const at = path ? path[1] : Object.keys(files).find((p) => !!id && files[p].id === id[1]);
    const f = at && files[at];
    if (m === 'GET') {
      if (!f) throw new GraphError(404, '없음', 'itemNotFound');
      return /\/content/.test(u) ? Uint8Array.from(new TextEncoder().encode(f.text)).buffer : { id: f.id, eTag: f.eTag, name: at!.split('/').pop() };
    }
    if (f && /conflictBehavior=fail/.test(u)) throw new GraphError(409, '이미 있음', 'nameAlreadyExists');
    if (f && headers && headers['If-Match'] && headers['If-Match'] !== f.eTag) throw new GraphError(412, '바뀜', 'preconditionFailed');
    files[at!] = { id: f ? f.id : `I${++n}`, eTag: `"e${++n}"`, text: new TextDecoder().decode(new Uint8Array(body!)) };
    return { id: files[at!].id, eTag: files[at!].eTag };
  };
  return { g, calls, files };
}

describe('시간표 짜기 초안 저장', () => {
  it('폴더도 파일도 없던 원드라이브에서 처음 열고, 저장하고, 다시 읽는다', async () => {
    const f = fake();
    const s = new TtStore(f.g);
    expect(await s.load()).toBeUndefined();
    const d = demoDouble();
    await s.save(d);
    // 폴더를 따로 만들지 않고 전체 경로로 올린다(없는 폴더는 서버가 만든다)
    expect(f.calls.filter((c) => c.indexOf('PUT') === 0)).toEqual(['PUT /drives/D/root:/앱 자료/대진고 편의 기능/시간표 짜기.json:/content?@microsoft.graph.conflictBehavior=fail']);
    const back = await new TtStore(f.g).load();
    expect(back!.jobs.length).toBe(d.jobs.length);
    // 두 번째부터는 읽은 판일 때만 덮어쓴다
    await s.save({ ...d, lunch: 3 });
    expect(f.calls[f.calls.length - 1]).toMatch(/^PUT \/drives\/D\/items\/I1\/content$/);
    expect((await new TtStore(f.g).load())!.lunch).toBe(3);
  });
  it('다른 창에서 먼저 저장했으면 덮어쓰지 않는다', async () => {
    const f = fake();
    const a = new TtStore(f.g);
    const b = new TtStore(f.g);
    await a.load();
    await b.load();
    await a.save(demoDouble());
    await expect(b.save(emptyDraft())).rejects.toBeInstanceOf(StoreConflictError);
  });
});
