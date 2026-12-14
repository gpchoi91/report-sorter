/**
 * 연수 확인 파일은 관리자·그 부서 담당자가 쓴 것만 인정(U-3)
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { ITrainState, ITraining, TrainingStore, reviewersOf, statusOf, trustReviews } from './training';
import { Graph, IDriveItem } from './graph';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const T: ITraining = { id: 't1', year: 2026, deptId: 'd1', deptName: '부', no: 1, title: '연수', required: true, end: '2026-12-31', target: 'all', by: 'm', byEmail: 'm@x', at: '' };
const state = (ok?: { by?: string }): ITrainState => ({
  t: T,
  subs: [{ email: 't@x', at: '2026-05-01T00:00:00Z' }],
  oks: ok ? [{ email: 't@x', at: '2026-05-02T00:00:00Z', by: ok.by }] : [],
  redos: []
});

describe('연수 확인 파일 쓴 분 확인(U-3)', () => {
  it('관리자·그 부서 담당자', () => {
    const now = { admins: ['a@x'], settings: { training: { managers: { d1: [{ name: 'm', email: 'M@x' }], d2: [{ name: 'o', email: 'o@x' }] } } } };
    expect(reviewersOf(T, now)).toEqual(['a@x', 'm@x']);
    expect(reviewersOf(T, undefined)).toBeUndefined();
  });
  it('선생님이 직접 만든 확인 파일은 인정하지 않는다', () => {
    const s = trustReviews(state({ by: 't@x' }), ['a@x', 'm@x']);
    expect(statusOf(s, 't@x')).toBe('submitted');
    expect(s.untrustedReviews).toBe(1);
  });
  it('쓴 분을 모르면 인정하지 않고, 담당자가 쓴 것은 인정한다', () => {
    expect(statusOf(trustReviews(state({}), ['m@x']), 't@x')).toBe('submitted');
    const ok = trustReviews(state({ by: 'm@x' }), ['a@x', 'm@x']);
    expect(statusOf(ok, 't@x')).toBe('ok');
    expect(ok.untrustedReviews).toBeUndefined();
  });
  it('학교 설정을 읽기 전(검사할 명단 없음)이면 그대로', () => {
    expect(statusOf(trustReviews(state({ by: 't@x' }), undefined), 't@x')).toBe('ok');
  });
  it('저장소가 폴더 목록의 lastModifiedBy로 걸러 읽는다', async () => {
    const enc = (s: string): ArrayBuffer => {
      const b = new TextEncoder().encode(s);
      const out = new ArrayBuffer(b.length);
      new Uint8Array(out).set(b);
      return out;
    };
    const kids: IDriveItem[] = [
      { id: 'meta', name: '연수.json', webUrl: '' },
      { id: 's', name: '제출 t@x.json', webUrl: '', lastModifiedDateTime: '2026-05-01T00:00:00Z' },
      { id: 'o', name: '확인 t@x.json', webUrl: '', lastModifiedDateTime: '2026-05-02T00:00:00Z', lastModifiedBy: { user: { email: 'T@x' } } }
    ];
    const g = {
      listChildren: async (): Promise<IDriveItem[]> => kids,
      downloadItem: async (): Promise<ArrayBuffer> => enc(JSON.stringify(T))
    } as unknown as Graph;
    const store = new TrainingStore(g, { driveId: 'D', folderId: 'F' }, 'C');
    store.reviewers = () => ['m@x'];
    const s = await store.read({ id: 'f', name: 't1', webUrl: '' }, 2026);
    expect(s && statusOf(s, 't@x')).toBe('submitted');
    kids[2] = { ...kids[2], lastModifiedBy: { user: { email: 'm@x' } } };
    const s2 = await store.read({ id: 'f', name: 't1', webUrl: '' }, 2026);
    expect(s2 && statusOf(s2, 't@x')).toBe('ok');
  });
});
