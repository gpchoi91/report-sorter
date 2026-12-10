import { DEFAULT_CONFIG, IAppData } from './config';
import { colName } from './enrollment';
import { Graph } from './graph';
import { INyHistory, INyPlan, applyPlan, changedSince, rollback, rollbackTarget } from './newYearApply';

// 가짜 Graph: 엑셀 시트 칸을 흉내 낸다(점검자 1회차 sim을 테스트로 옮김)
interface ICell {
  v: string | number;
  f?: string;
}
type Sheets = Record<string, { r0: number; c0: number; rows: (string | ICell)[][] }>;

function colIndex(x: string): number {
  let n = 0;
  for (const ch of x) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}

function fake(sheets: Sheets, opt: { eTag?: string; failReplace?: boolean; status404?: boolean } = {}): {
  graph: Graph;
  calls: string[];
  cells: Record<string, Record<string, ICell>>;
} {
  const cells: Record<string, Record<string, ICell>> = {};
  for (const n of Object.keys(sheets)) {
    cells[n] = {};
    const s = sheets[n];
    s.rows.forEach((row, ri) =>
      row.forEach((c, ci) => {
        if (c === '') return;
        cells[n][`${s.r0 + ri},${s.c0 + ci}`] = typeof c === 'object' ? c : { v: c };
      })
    );
  }
  const calls: string[] = [];
  let eTag = opt.eTag || '1';
  const parse = (a: string): { c1: number; r1: number; c2: number; r2: number } => {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a)!;
    return { c1: colIndex(m[1]), r1: +m[2], c2: colIndex(m[3]), r2: +m[4] };
  };
  const g = {
    async call(method: string, url: string, body?: { values?: (string | number)[][]; applyTo?: string }): Promise<unknown> {
      const u = decodeURIComponent(url);
      calls.push(`${method} ${u}${body && body.values ? ` rows=${body.values.length}` : ''}`);
      if (/\/content$/.test(u)) return new ArrayBuffer(8);
      let m = /worksheets\/([^/]+)\/usedRange/.exec(u);
      if (m) {
        const n = m[1];
        const keys = Object.keys(cells[n]);
        const rs = keys.map((k) => +k.split(',')[0]);
        const cs = keys.map((k) => +k.split(',')[1]);
        const r1 = Math.min(...rs);
        const r2 = Math.max(...rs);
        const c1 = Math.min(...cs);
        const c2 = Math.max(...cs);
        const values: (string | number)[][] = [];
        const formulas: (string | number)[][] = [];
        for (let r = r1; r <= r2; r++) {
          const vr: (string | number)[] = [];
          const fr: (string | number)[] = [];
          for (let c = c1; c <= c2; c++) {
            const x = cells[n][`${r},${c}`];
            vr.push(x ? x.v : '');
            fr.push(x ? x.f || x.v : '');
          }
          values.push(vr);
          formulas.push(fr);
        }
        return { address: `${n}!${colName(c1)}${r1}:${colName(c2)}${r2}`, values, formulas };
      }
      if (/\/protection$/.test(u)) return { protected: false };
      m = /worksheets\/([^/]+)\/range\(address='([^']+)'\)(\/clear)?/.exec(u);
      if (m) {
        const n = m[1];
        const r = parse(m[2]);
        if (m[3]) {
          for (let R = r.r1; R <= r.r2; R++)
            for (let C = r.c1; C <= r.c2; C++) {
              const x = cells[n][`${R},${C}`];
              if (x && !x.f) delete cells[n][`${R},${C}`];
            }
          return {};
        }
        const vals = body!.values!;
        if (vals.length !== r.r2 - r.r1 + 1 || vals[0].length !== r.c2 - r.c1 + 1) throw new Error(`모양 다름 ${m[2]}`);
        vals.forEach((row, ri) =>
          row.forEach((v, ci) => {
            const k = `${r.r1 + ri},${r.c1 + ci}`;
            if (cells[n][k] && cells[n][k].f) throw new Error(`수식 칸에 씀 ${k}`);
            if (v !== '') cells[n][k] = { v };
            else delete cells[n][k];
          })
        );
        eTag = `${eTag}+`;
        return {};
      }
      if (/\?\$select=/.test(u)) {
        if (opt.status404) throw Object.assign(new Error('없음'), { status: 404 });
        return { id: 'f', name: '명단.xlsx', webUrl: 'u', eTag, parentReference: { id: 'p' } };
      }
      return {};
    },
    async getItemByPath(): Promise<{ id: string }> {
      return { id: 'f' };
    },
    async uploadIn(_d: string, _p: string, path: string): Promise<{ id: string; name: string; webUrl: string }> {
      calls.push(`BACKUP ${path}`);
      return { id: 'b', name: path.split('/').pop()!, webUrl: 'u' };
    },
    async replaceContent(): Promise<void> {
      calls.push('REPLACE');
      if (opt.failReplace) throw new Error('잠김');
    },
    async resolveShare(): Promise<never> {
      throw new Error('링크 없음');
    }
  };
  return { graph: g as unknown as Graph, calls, cells };
}

const DATA = { rosterDriveId: 'd', settings: {}, settingsLoc: { driveId: 'd', path: '설정' } } as unknown as Pick<IAppData, 'rosterDriveId' | 'settings' | 'settingsLoc'>;
const REF = { driveId: 'd', id: 'f', name: '명단.xlsx', parentId: 'p', webUrl: 'u', eTag: '1' };
const HEAD = ['학년', '반', '담임', '담임 이메일'];

// 제목 한 줄 + B열부터 시작, '담임 이메일' 열은 수식
const sheetHr = (): Sheets => ({
  '담임 명단': {
    r0: 1,
    c0: 1,
    rows: [['담임 명단'], HEAD, ['1', '1', '김옛', { v: 'a@s', f: '=X1' }], ['1', '2', '이옛', { v: 'b@s', f: '=X2' }], ['1', '3', '박옛', { v: 'c@s', f: '=X3' }]]
  }
});
const planHr = (rows: string[][], expect: number, eTag = '1'): INyPlan => ({
  year: 2027,
  roster: { ref: { ...REF, eTag }, sheets: [{ kind: 'homeroom', sheet: '담임 명단', header: HEAD, rows }], expect: { homerooms: expect } }
});

describe('새 학년도: 바꾸기(가짜 Graph)', () => {
  it('제목 줄·B열 시작을 맞추고, 수식 열은 건드리지 않고, 보관본·중간 기록을 먼저 남긴다', async () => {
    const f = fake(sheetHr());
    const saved: INyHistory[] = [];
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr([['1', '1', '최새', ''], ['1', '2', '정새', '']], 2), '나', undefined, async (h) => {
      saved.push(h);
      expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(false);
    });
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    expect(saved.length).toBe(1);
    expect(saved[0].status).toBe('running');
    expect(f.calls.some((c) => c.indexOf('BACKUP 보관/명단(2027학년도 바꾸기 전') === 0)).toBe(true);
    // 머리글은 2번째 줄(B2:E2) → 3번째 줄부터 B~D열만 씀(E열은 수식)
    expect(f.calls.filter((c) => c.indexOf('PATCH') === 0).map((c) => /address='([^']+)'/.exec(c)![1])).toEqual(['B3:D4']);
    expect(f.cells['담임 명단']['3,3'].v).toBe('최새');
    expect(f.cells['담임 명단']['5,3']).toBeUndefined();
    expect(f.cells['담임 명단']['5,4'].f).toBe('=X3');
    expect(r.warnings.join(' ')).toContain('수식 열(담임 이메일)');
    expect(r.history!.status).toBe('done');
    expect(r.history!.backups[0].afterETag).toBeDefined();
  });

  it('미리 본 뒤 파일이 바뀌었으면(eTag 다름) 아무것도 쓰지 않는다', async () => {
    const f = fake(sheetHr(), { eTag: '9' });
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr([['1', '1', '최새', '']], 1), '나');
    expect(r.ok).toBe(false);
    expect(r.error).toContain('바뀌었습니다');
    expect(f.calls.some((c) => /^(PATCH|POST)/.test(c) || c === 'REPLACE' || c.indexOf('BACKUP') === 0)).toBe(false);
  });

  it('eTag가 없으면 비교할 수 없으니 막는다', async () => {
    const f = fake(sheetHr());
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr([['1', '1', '최새', '']], 1, ''), '나');
    expect(r.ok).toBe(false);
    expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(false);
  });

  it('중간 기록을 남기지 못하면 시작하지 않는다', async () => {
    const f = fake(sheetHr());
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr([['1', '1', '최새', '']], 1), '나', undefined, async () => {
      throw new Error('설정 저장 실패');
    });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('아무것도 바꾸지 않음');
    expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(false);
    expect(r.restored).toBeFalsy();
  });

  it('다시 읽은 수가 다르면 그 파일만 보관본으로 되돌린다', async () => {
    const f = fake(sheetHr());
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr([['1', '1', '최새', '']], 5), '나');
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(true);
    expect(f.calls.filter((c) => c === 'REPLACE').length).toBe(1);
    expect(r.history!.status).toBe('failed');
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('자동 복구도 못 하면 되돌리기 단추가 남는다', async () => {
    const f = fake(sheetHr(), { failReplace: true });
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr([['1', '1', '최새', '']], 5), '나');
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(false);
    expect(rollbackTarget([r.history!])).toBe(r.history);
  });

  it('400줄이 넘으면 나눠 쓴다', async () => {
    const f = fake(sheetHr());
    const rows: string[][] = [];
    for (let i = 0; i < 401; i++) rows.push([String(1 + Math.floor(i / 40)), String((i % 40) + 1), `교사${i}`, '']);
    await applyPlan(f.graph, DEFAULT_CONFIG, DATA, planHr(rows, 401), '나');
    expect(f.calls.filter((c) => c.indexOf('PATCH') === 0).map((c) => /address='([^']+)'/.exec(c)![1])).toEqual(['B3:D402', 'B403:D403']);
  });
});

describe('새 학년도: 되돌리기', () => {
  const h = (x: Partial<INyHistory> = {}): INyHistory => ({
    at: '2027-03-01T00:00:00Z',
    by: '나',
    year: 2027,
    parts: ['담임 명단'],
    status: 'done',
    backups: [{ kind: 'roster', driveId: 'd', id: 'b', name: '보관.xlsx', webUrl: 'u', target: { driveId: 'd', id: 'f', name: '명단.xlsx', webUrl: 'u' }, afterETag: '1' }],
    ...x
  });

  it('가장 최근 기록 하나만 되돌릴 수 있다', () => {
    expect(rollbackTarget([])).toBeUndefined();
    expect(rollbackTarget([h()])).toBeDefined();
    expect(rollbackTarget([h({ status: 'running' })])).toBeDefined();
    expect(rollbackTarget([h({ rolledBackAt: 'x' })])).toBeUndefined();
    expect(rollbackTarget([h({ backups: [] }), h()])).toBeUndefined();
  });

  it('바꾼 뒤 고친 파일을 알려 준다', async () => {
    expect(await changedSince(fake(sheetHr()).graph, h())).toEqual([]);
    expect((await changedSince(fake(sheetHr(), { eTag: '2' }).graph, h())).length).toBe(1);
    // 바꾼 직후 eTag를 모르면 고친 것으로 본다
    expect((await changedSince(fake(sheetHr()).graph, h({ backups: [{ ...h().backups[0], afterETag: undefined }] }))).length).toBe(1);
  });

  it('지금 내용을 보관한 뒤 되돌리고, 되돌린 파일에 표시한다', async () => {
    const f = fake(sheetHr());
    const r = await rollback(f.graph, h());
    expect(r.warnings).toEqual([]);
    expect(f.calls.some((c) => c.indexOf('BACKUP 보관/명단(되돌리기 전') === 0)).toBe(true);
    expect(f.calls.filter((c) => c === 'REPLACE').length).toBe(1);
    expect(r.history.rolledBackAt).toBeDefined();
    expect(r.history.backups[0].rolledBackAt).toBeDefined();
    expect(rollbackTarget([r.history])).toBeUndefined();
  });

  it('되돌리지 못하면 기록을 남기지 않아 다시 누를 수 있다', async () => {
    const r = await rollback(fake(sheetHr(), { failReplace: true }).graph, h());
    expect(r.warnings.length).toBe(1);
    expect(r.history.rolledBackAt).toBeUndefined();
    expect(rollbackTarget([r.history])).toBeDefined();
  });
});
