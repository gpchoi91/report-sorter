/**
 * 사용 기록: 1년이 지난 달 지우기(2026-12-26 선생님 결정). 가짜 폴더만 쓴다.
 */
import { AUDIT_FOLDER, auditMonths, oldAuditMonths, purgeOldAudit } from './audit';
import { Graph } from './graph';

type Item = { id: string; name: string; folder?: object; lastModifiedDateTime?: string };
const dir = (name: string, at?: string): Item => ({ id: `I:${name}`, name, folder: {}, lastModifiedDateTime: at });
const NOW = new Date(2026, 11, 26, 9);
const STAMP = NOW.toISOString();
const LOC = { driveId: 'D', folderId: 'F' };

describe('남길 달', () => {
  it('이번 달부터 1년 전 같은 달까지 13개, 해가 바뀌어도', () => {
    const m = auditMonths(NOW);
    expect(m).toHaveLength(13);
    expect(m[0]).toBe('2026-12');
    expect(m[12]).toBe('2025-12');
    // 31일에도 달을 건너뛰지 않는다
    expect(auditMonths(new Date(2027, 2, 31)).slice(0, 3)).toEqual(['2027-03', '2027-02', '2027-01']);
  });
});

describe('지울 달 고르기', () => {
  it('경계: 2025-12는 남기고 2025-11과 그 앞만. 화면이 고르게 하는 달은 하나도 없다', () => {
    const items = auditMonths(NOW).concat(['2025-11', '2025-10', '2024-01', '2027-03']).map((m) => dir(m, STAMP));
    const old = oldAuditMonths(items, NOW);
    expect(old).toEqual(['2024-01', '2025-10', '2025-11']);
    expect(old.filter((m) => auditMonths(NOW).indexOf(m) >= 0)).toEqual([]);
  });

  it('이름이 조금이라도 다르거나 폴더가 아니면 건드리지 않는다', () => {
    const odd = ['2025-00', '2025-13', '2025-1', '2025-011', '2025-11 (2)', ' 2025-11', '2025-11-01', '2025_11', '202511', '25-11', '보관', '2025-11\n', '2025-11.json'];
    const file: Item = { id: 'x', name: '2025-10', lastModifiedDateTime: STAMP };
    expect(oldAuditMonths(odd.map((n) => dir(n, STAMP)).concat([file]), NOW)).toEqual([]);
  });

  it('컴퓨터 시계가 몇 해 앞서 가도 서버가 적은 가장 새 시각을 기준으로 하고, 미래 이름 폴더에도 속지 않는다', () => {
    const items = [dir('2029-05', STAMP), dir('2026-12', STAMP), dir('2026-01', STAMP), dir('2025-12', STAMP), dir('2025-11', STAMP)];
    expect(oldAuditMonths(items, new Date(2029, 4, 1))).toEqual(['2025-11']);
    // 시계가 늦으면 덜 지울 뿐
    expect(oldAuditMonths(items, new Date(2026, 5, 1))).toEqual([]);
    // 서버 시각을 하나도 모르면 지우지 않는다
    expect(oldAuditMonths(items.map((i) => dir(i.name)), NOW)).toEqual([]);
  });
});

describe('지우기', () => {
  const fake = (items: Item[], failOn?: string): { g: Graph; asked: string[] } => {
    const asked: string[] = [];
    const g = {
      childAt: async (d: string, f: string, rel: string) => (d === 'D' && f === 'F' && rel === AUDIT_FOLDER ? { id: 'LOG' } : undefined),
      listChildren: async (_d: string, id: string) => (id === 'LOG' ? items : []),
      deleteAt: async (d: string, f: string, rel: string) => {
        asked.push(`${d}/${f}/${rel}`);
        if (rel === failOn) throw new Error('423');
        return true;
      }
    };
    return { g: g as unknown as Graph, asked };
  };
  beforeEach(() => {
    jest.useFakeTimers().setSystemTime(NOW);
  });
  afterEach(() => {
    jest.useRealTimers();
  });

  it("'사용 기록' 폴더 바로 아래의 오래된 달만 지우고, 한 달이 실패해도 나머지는 지운다", async () => {
    const { g, asked } = fake([dir('2025-09', STAMP), dir('2025-10', STAMP), dir('2025-11', STAMP), dir('2025-12', STAMP), dir('2026-12', STAMP), dir('메모', STAMP)], '2025-10');
    await expect(purgeOldAudit(g, LOC)).resolves.toEqual(['2025-09', '2025-11']);
    expect(asked).toEqual(['D/LOG/2025-09', 'D/LOG/2025-10', 'D/LOG/2025-11']);
  });

  it("'사용 기록' 폴더가 없으면 아무것도 하지 않는다", async () => {
    const { g, asked } = fake([dir('2025-09', STAMP)]);
    await expect(purgeOldAudit(g, { driveId: 'D', folderId: '다른곳' })).resolves.toEqual([]);
    expect(asked).toEqual([]);
  });

  it('휴지통으로 가는 보통 지우기(DELETE)만 쓰고 완전히 지우기(permanentDelete)는 쓰지 않는다', async () => {
    const g = new Graph({ getToken: async () => 't' } as unknown as ConstructorParameters<typeof Graph>[0]);
    const calls: string[] = [];
    g.call = (async (method: string, url: string) => {
      calls.push(`${method} ${decodeURIComponent(url).split('?')[0]}`);
      if (/children$/.test(url.split('?')[0])) return { value: [dir('2025-11', STAMP), dir('2026-12', STAMP)] };
      return method === 'GET' ? { id: /2025-11/.test(url) ? 'OLD' : 'LOG' } : undefined;
    }) as unknown as Graph['call'];
    await expect(purgeOldAudit(g, LOC)).resolves.toEqual(['2025-11']);
    expect(calls.filter((c) => !/^GET /.test(c))).toEqual(['DELETE /drives/D/items/OLD']);
  });
});
