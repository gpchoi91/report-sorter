// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { DEFAULT_CONFIG, IAppData } from './config';
import { currentSchoolYear } from './classify';
import { colName } from './enrollment';
import { setAppEnv } from './env';
import { loadExcelJS } from './excelSplit';
import { Graph } from './graph';
import { setDetailWriter } from './newYear';
import { clubListBook } from './myClassStore';
import { INyFileRef, INyHistory, INyPlan, INySheetPlan, NySheetKind, applyPlan, applySenColumn, restoreSen, routeSheets, carryFrom, changedSince, staleUnfinished, fileRef, nyTiming, retryLocked, retryOnce, rollback, rollbackTarget, testBlocked } from './newYearApply';

// 가짜 Graph: 엑셀 온라인 칸·잠김·보호·서식을 흉내 낸다. 오류 상황마다 opt로 켠다
interface ICell {
  v: string | number;
  f?: string;
}
type Sheets = Record<string, { r0: number; c0: number; rows: (string | ICell)[][] }>;
interface IOpt {
  eTag?: string;
  /** replaceContent가 423으로 실패하는 횟수 */
  lockReplace?: number;
  /** PATCH가 423으로 실패하는 횟수 */
  lockPatch?: number;
  /** n번째 PATCH가 이 상태로 실패(다시 해도 안 됨) */
  failPatch?: { at: number; status: number };
  protect?: 'plain' | 'password';
  reprotectFails?: boolean;
  /** 시트별 첫 데이터 줄 서식 */
  formats?: Record<string, string[]>;
  /** 시트를 id로 부르게 한다 */
  ids?: boolean;
  failBackup?: boolean;
  /** 보관본 내려받기가 404 */
  backup404?: boolean;
  failClub?: boolean;
  /** 다 쓴 뒤 이 칸 값을 바꿔 놓는다(다시 읽기 확인 시험) */
  corrupt?: { sheet: string; key: string; v: string };
  modifiedAt?: string;
  modifiedBy?: string;
  parentPath?: string;
  /** replaceContent가 500으로 실패하는 횟수(서버에는 적용됐을 수 있는 경우) */
  replace500?: number;
  /** 미리 있는 파일 내용(id → 내용) */
  files?: Record<string, ArrayBuffer>;
  /** 없는 항목 id(내려받기 404) */
  missing?: string[];
  /** 위 폴더 사슬(id → 이름·부모) */
  parents?: Record<string, { name: string; parent?: string; path?: string }>;
  /** 앱 설정 폴더('설정/' 아래) 파일(상대 경로 → 내용). 없으면 설정 폴더 파일은 없음 */
  settingsFiles?: Record<string, ArrayBuffer>;
  /** replaceContent가 If-Match와 다르면 412 */
  replaceETag?: string;
  /** 첫 PATCH(시트 칸 쓰기) 뒤에 한 번 부른다 */
  afterFirstPatch?: () => void;
}

function colIndex(x: string): number {
  let n = 0;
  for (const ch of x) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}
const status = (st: number, msg = '실패'): Error => Object.assign(new Error(msg), { status: st });

function fake(sheets: Sheets, opt: IOpt = {}): {
  graph: Graph;
  calls: string[];
  cells: Record<string, Record<string, ICell>>;
  files: Record<string, ArrayBuffer>;
  settings: Record<string, string>;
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
  const files: Record<string, ArrayBuffer> = { ...(opt.files || {}) };
  // 앱 설정 폴더 파일: 경로 → id(설정0, 설정1 …)
  const setIds: Record<string, string> = {};
  const setFile = (rel: string, buf: ArrayBuffer): string => {
    const sid = setIds[rel] || (setIds[rel] = `set${Object.keys(setIds).length}`);
    files[sid] = buf;
    return sid;
  };
  Object.keys(opt.settingsFiles || {}).forEach((rel) => setFile(rel, opt.settingsFiles![rel]));
  const setItem = (rel: string): { id: string; name: string; eTag: string } | undefined =>
    setIds[rel] ? { id: setIds[rel], name: rel.split('/').pop()!, eTag: `e${setIds[rel]}` } : undefined;
  let replace500 = opt.replace500 || 0;
  let eTag = opt.eTag || '1';
  let lockReplace = opt.lockReplace || 0;
  let lockPatch = opt.lockPatch || 0;
  let patchCount = 0;
  let protectedNow = !!opt.protect;
  const idOf = (n: string): string => `{W${Object.keys(cells).indexOf(n)}}`;
  const sheetOf = (seg: string): string => {
    const d = decodeURIComponent(seg);
    if (opt.ids) {
      const n = Object.keys(cells).find((k) => idOf(k) === d);
      if (!n) throw status(404, `시트 없음 ${d}`);
      return n;
    }
    if (!cells[d]) throw status(404, `시트 없음 ${d}`);
    return d;
  };
  const parse = (a: string): { c1: number; r1: number; c2: number; r2: number } => {
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(a)!;
    return { c1: colIndex(m[1]), r1: +m[2], c2: colIndex(m[3] || m[1]), r2: +(m[4] || m[2]) };
  };
  const g = {
    async call(method: string, url: string, body?: { values?: (string | number)[][]; applyTo?: string }): Promise<unknown> {
      calls.push(`${method} ${decodeURIComponent(url)}${body && body.values ? ` rows=${body.values.length}` : ''}`);
      const item = /\/items\/([^/?]+)/.exec(url);
      const id = item ? item[1] : '';
      if (method === 'PUT' && /\/content$/.test(url) && id.indexOf('set') === 0) {
        files[id] = body as unknown as ArrayBuffer;
        return { id };
      }
      if (/\/content$/.test(url)) {
        if ((id.charAt(0) === 'b' && opt.backup404) || (opt.missing && opt.missing.indexOf(id) >= 0)) throw status(404);
        return files[id] || new ArrayBuffer(8);
      }
      if (/\/worksheets\?\$select=id,name$/.test(url)) return opt.ids ? { value: Object.keys(cells).map((n) => ({ id: idOf(n), name: n })) } : { value: [] };
      let m = /worksheets\/([^/?]+)\/usedRange/.exec(url);
      if (m) {
        const n = sheetOf(m[1]);
        const keys = Object.keys(cells[n]);
        if (!keys.length) return { address: `${n}!A1`, values: [['']], formulas: [['']] };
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
      m = /worksheets\/([^/?]+)\/protection(\/(unprotect|protect))?$/.exec(url);
      if (m) {
        if (!m[3]) return { protected: protectedNow };
        if (m[3] === 'unprotect') {
          if (opt.protect === 'password') throw status(400, '암호');
          protectedNow = false;
          return {};
        }
        if (opt.reprotectFails) throw status(500);
        protectedNow = true;
        return {};
      }
      m = /worksheets\/([^/?]+)\/range\(address='([^']+)'\)(\/clear)?(\?\$select=numberFormat)?/.exec(url);
      if (m) {
        const n = sheetOf(m[1]);
        const r = parse(m[2]);
        if (m[4]) return opt.formats && opt.formats[n] ? { numberFormat: [opt.formats[n]] } : {};
        const fmt = (opt.formats && opt.formats[n]) || [];
        const c0 = sheets[n].c0;
        if (m[3]) {
          for (let R = r.r1; R <= r.r2; R++)
            for (let C = r.c1; C <= r.c2; C++) {
              const x = cells[n][`${R},${C}`];
              if (x && !x.f) delete cells[n][`${R},${C}`];
            }
          eTag = `${eTag}+`;
          return {};
        }
        patchCount++;
        if (lockPatch > 0) {
          lockPatch--;
          throw status(423, '잠김');
        }
        if (opt.failPatch && patchCount === opt.failPatch.at) throw status(opt.failPatch.status);
        const vals = body!.values!;
        if (vals.length !== r.r2 - r.r1 + 1 || vals[0].length !== r.c2 - r.c1 + 1) throw new Error(`모양 다름 ${m[2]}`);
        vals.forEach((row, ri) =>
          row.forEach((v, ci) => {
            const C = r.c1 + ci;
            const k = `${r.r1 + ri},${C}`;
            if (cells[n][k] && cells[n][k].f) throw new Error(`수식 칸에 씀 ${k}`);
            // 엑셀처럼: 텍스트(@) 열은 '까지 글자로 남고, 아니면 앞 '는 사라짐
            const text = fmt[C - c0] === '@';
            const val = typeof v === 'string' && !text && v.charAt(0) === "'" ? v.slice(1) : v;
            if (val !== '') cells[n][k] = { v: val };
            else delete cells[n][k];
          })
        );
        if (opt.corrupt && opt.corrupt.sheet === n) cells[n][opt.corrupt.key] = { v: opt.corrupt.v };
        if (opt.afterFirstPatch) {
          opt.afterFirstPatch();
          opt.afterFirstPatch = undefined;
        }
        eTag = `${eTag}+`;
        return {};
      }
      if (opt.parents && opt.parents[id] && /\?\$select=name,folder,parentReference/.test(url)) {
        const pr = opt.parents[id];
        return { name: pr.name, folder: {}, parentReference: pr.parent || pr.path ? { id: pr.parent, path: pr.path } : undefined };
      }
      if (/\?\$select=/.test(url)) {
        const name = id === 's' ? '대진고 선생님 통합 자료.xlsx' : '대진고 학생 통합 자료.xlsx';
        return {
          id,
          name,
          webUrl: 'u',
          eTag: id === 's' ? '1' : eTag,
          parentReference: { id: 'p', path: opt.parentPath },
          lastModifiedDateTime: opt.modifiedAt,
          lastModifiedBy: opt.modifiedBy ? { user: { displayName: opt.modifiedBy } } : undefined
        };
      }
      return {};
    },
    async getItemByPath(_d: string, path: string): Promise<{ id: string } | undefined> {
      if (path.indexOf('설정/') === 0) return setItem(path.slice(3));
      return { id: path.indexOf('선생님') >= 0 ? 's' : 'f' };
    },
    async downloadItem(it: { id: string }): Promise<ArrayBuffer> {
      calls.push(`DOWNLOAD ${it.id}`);
      return files[it.id] || new ArrayBuffer(8);
    },
    async uploadIn(_d: string, _p: string, path: string): Promise<{ id: string; name: string; webUrl: string }> {
      calls.push(`BACKUP ${path}`);
      if (opt.failBackup) throw status(507, '저장 공간 부족');
      return { id: `b${calls.length}`, name: path.split('/').pop()!, webUrl: 'u' };
    },
    async replaceContent(_d: string, id: string, buf: ArrayBuffer, ifMatch?: string): Promise<void> {
      calls.push(`REPLACE ${id}`);
      if (opt.replaceETag && ifMatch && ifMatch !== opt.replaceETag) throw status(412, '판 다름');
      if (replace500 > 0) {
        replace500--;
        files[id] = buf;
        throw status(500, '서버 오류');
      }
      if (lockReplace > 0) {
        lockReplace--;
        throw status(423, '잠김');
      }
      files[id] = buf;
    },
    async upload(_d: string, path: string, buf: ArrayBuffer, conflict?: string): Promise<unknown> {
      calls.push(`UPLOAD ${path}`);
      if (opt.failClub) throw status(403, '권한 없음');
      if (path.indexOf('설정/') === 0) {
        let rel = path.slice(3);
        if (setIds[rel] && conflict === 'fail') throw status(409, '있음');
        if (setIds[rel] && conflict === 'rename') rel = rel.replace(/\.xlsx$/, ' 1.xlsx');
        return { id: setFile(rel, buf), name: rel.split('/').pop() };
      }
      return {};
    },
    async uploadAt(): Promise<unknown> {
      calls.push('UPLOAD');
      if (opt.failClub) throw status(403, '권한 없음');
      return {};
    },
    async resolveShare(): Promise<never> {
      throw new Error('링크 없음');
    }
  };
  return { graph: g as unknown as Graph, calls, cells, files, settings: setIds };
}

const DATA = { rosterDriveId: 'd', settings: {}, settingsLoc: { driveId: 'd', path: '설정' } } as unknown as Pick<IAppData, 'rosterDriveId' | 'settings' | 'settingsLoc'>;
const REF: INyFileRef = { driveId: 'd', id: 'f', name: '대진고 학생 통합 자료.xlsx', parentId: 'p', webUrl: 'u', eTag: '1' };
const SREF: INyFileRef = { driveId: 'd', id: 's', name: '대진고 선생님 통합 자료.xlsx', parentId: 'p', webUrl: 'u', eTag: '1' };
const HEAD = ['학년', '반', '담임', '담임 이메일'];

// 제목 한 줄 + B열부터 시작, '담임 이메일' 열은 수식
const sheetHr = (): Sheets => ({
  '반·담임': {
    r0: 1,
    c0: 1,
    rows: [['담임 명단'], HEAD, ['1', '1', '김옛', { v: 'a@s', f: '=X1' }], ['1', '2', '이옛', { v: 'b@s', f: '=X2' }], ['1', '3', '박옛', { v: 'c@s', f: '=X3' }]]
  }
});
// 수식 없는 담임 명단(A1부터)
const sheetHr2 = (): Sheets => ({
  '반·담임': { r0: 1, c0: 0, rows: [HEAD, ['1', '1', '김옛', 'a@s'], ['1', '2', '이옛', 'b@s']] }
});
const planHr = (rows: string[][], expect: number, eTag = '1'): INyPlan => ({
  year: 2027,
  roster: { ref: { ...REF, eTag }, sheets: [{ kind: 'homeroom', sheet: '반·담임', header: HEAD, rows }], expect: { homerooms: expect } }
});
const ROWS2 = [
  ['1', '1', '최새', 'x@s'],
  ['1', '2', '정새', 'y@s']
];
const patches = (calls: string[]): string[] => calls.filter((c) => c.indexOf('PATCH') === 0).map((c) => /address='([^']+)'/.exec(c)![1]);
const run = (f: ReturnType<typeof fake>, plan: INyPlan, extra?: { save?: (h: INyHistory) => Promise<void>; carry?: INyHistory }): ReturnType<typeof applyPlan> =>
  applyPlan(f.graph, DEFAULT_CONFIG, DATA, plan, '나', undefined, extra && extra.save, extra && extra.carry);

async function scheduleBook(teachers: string[], classes: string[], names: [string, string] = ['교사', '학급']): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const t = wb.addWorksheet(names[0]);
  t.addRow(['교사', '월']);
  t.addRow(['', '1교시']);
  teachers.forEach((n) => t.addRow([n, '209 국어']));
  const c = wb.addWorksheet(names[1]);
  c.addRow(['학급', '월']);
  c.addRow(['', '1교시']);
  classes.forEach((n) => c.addRow([n, '국어']));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 지금 선생님 통합 자료(격자 시트 사이에 다른 시트가 있음) */
async function teacherBook(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('작성 방법').addRow(['안내']);
  wb.addWorksheet('선생님').addRow(['이름', '이메일']);
  const co = wb.addWorksheet('담당 수업');
  co.addRow(['학년도', 2026]);
  co.addRow(['학기', 2]);
  co.addRow([]);
  co.addRow(['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목']);
  const t = wb.addWorksheet('교사 시간표');
  t.addRow(['교사', '월']);
  t.addRow(['', '1교시']);
  t.addRow(['옛선생', '국어']);
  const c = wb.addWorksheet('학급 시간표');
  c.addRow(['학급', '월']);
  c.addRow(['', '1교시']);
  c.addRow(['1-1', '국어']);
  wb.addWorksheet('시정표').addRow(['1교시', '08:40']);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

beforeAll(() => {
  nyTiming.retryMs = [1, 1, 1, 1];
});
afterEach(() => {
  setDetailWriter(undefined);
  setAppEnv('production');
});

describe('새 학년도 바꾸기: 정상 흐름', () => {
  it('제목 줄·B열 시작을 맞추고, 수식 열은 건드리지 않고, 보관본·중간 기록을 먼저 남긴다', async () => {
    const f = fake(sheetHr());
    const saved: INyHistory[] = [];
    const r = await run(f, planHr([['1', '1', '최새', ''], ['1', '2', '정새', '']], 2), {
      save: async (h) => {
        saved.push(h);
        expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(false);
      }
    });
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    expect(saved.length).toBe(1);
    expect(saved[0].status).toBe('running');
    expect(f.calls.some((c) => c.indexOf('BACKUP 보관/대진고 학생 통합 자료(2027학년도 바꾸기 전') === 0)).toBe(true);
    // 머리글은 2번째 줄(B2:E2) → 3번째 줄부터 B~D열만 씀(E열은 수식), 남는 5번째 줄만 비움
    expect(patches(f.calls)).toEqual(['B3:D4']);
    expect(f.calls.some((c) => /B5:D5'\)\/clear/.test(c))).toBe(true);
    expect(f.cells['반·담임']['3,3'].v).toBe('최새');
    expect(f.cells['반·담임']['5,3']).toBeUndefined();
    expect(f.cells['반·담임']['5,4'].f).toBe('=X3');
    expect(r.warnings.join(' ')).toContain('수식 열(담임 이메일)');
    expect(r.history!.status).toBe('done');
    expect(r.history!.backups[0].afterETag).toBeDefined();
    expect(r.history!.backups[0].afterAt).toBeDefined();
  });

  it('400줄이 넘으면 나눠 쓴다', async () => {
    const f = fake(sheetHr());
    const rows: string[][] = [];
    for (let i = 0; i < 401; i++) rows.push([String(1 + (Math.floor(i / 20) % 3)), String((i % 20) + 1), `교사${i}`, '']);
    await run(f, planHr(rows, 401));
    expect(patches(f.calls)).toEqual(['B3:D402', 'B403:D403']);
  });

  it('정확히 400줄이면 한 번에 쓴다', async () => {
    const f = fake(sheetHr2());
    const rows: string[][] = [];
    for (let i = 0; i < 400; i++) rows.push(['1', String(i + 1), `교사${i}`, '']);
    await run(f, planHr(rows, 400));
    expect(patches(f.calls)).toEqual(['A2:D401']);
  });

  it('줄이 늘면 남는 줄 지우기를 보내지 않는다', async () => {
    const f = fake(sheetHr2());
    await run(f, planHr([['1', '1', 'a', ''], ['1', '2', 'b', ''], ['1', '3', 'c', '']], 3));
    expect(f.calls.some((c) => /\/clear/.test(c))).toBe(false);
  });

  it('새 줄이 0줄이면 옛 줄을 모두 비운다', async () => {
    const f = fake(sheetHr2());
    const r = await run(f, planHr([], 0));
    expect(r.ok).toBe(true);
    expect(patches(f.calls)).toEqual([]);
    expect(f.calls.some((c) => /A2:D3'\)\/clear/.test(c))).toBe(true);
  });

  it('시트는 이름 대신 id로 부른다(괄호 든 시트 이름을 주소에 넣지 않음)', async () => {
    const f = fake(sheetHr2(), { ids: true });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(true);
    expect(f.calls.filter((c) => /worksheets\/반·담임/.test(c))).toEqual([]);
    expect(f.calls.some((c) => /worksheets\/\{W0\}\/range/.test(c))).toBe(true);
  });

  it("텍스트(@) 서식 열에는 '를 붙이지 않는다", async () => {
    const H5 = ['학년', '반', '담임', '담임 이메일', '교실'];
    const f = fake({ '반·담임': { r0: 1, c0: 0, rows: [H5, ['1', '1', '김옛', 'a@s', '1-1']] } }, { formats: { '반·담임': ['General', 'General', 'General', 'General', '@'] } });
    const r = await run(f, { year: 2027, roster: { ref: REF, sheets: [{ kind: 'homeroom', sheet: '반·담임', header: H5, rows: [['1', '1', '최새', 'x@s', '2-1']] }], expect: { homerooms: 1 } } });
    expect(r.error).toBeUndefined();
    expect(f.cells['반·담임']['2,4'].v).toBe('2-1');
  });

  it("일반 서식 열의 '2-1' 같은 글자는 '를 붙여 날짜로 바뀌지 않게 쓰고, 다시 읽어도 같다", async () => {
    const H5 = ['학년', '반', '담임', '담임 이메일', '교실'];
    const f = fake({ '반·담임': { r0: 1, c0: 0, rows: [H5, ['1', '1', '김옛', 'a@s', '1-1']] } });
    const r = await run(f, { year: 2027, roster: { ref: REF, sheets: [{ kind: 'homeroom', sheet: '반·담임', header: H5, rows: [['1', '1', '최새', 'x@s', '2-1']] }], expect: { homerooms: 1 } } });
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(true);
    expect(f.cells['반·담임']['2,4'].v).toBe('2-1');
  });

  it('이동반 편성 머리글 위 학년도·학기 칸도 바꾼다', async () => {
    const head = ['학년', '블록', '이동반', '개설강의실', '교사'];
    const f = fake({ '담당 수업': { r0: 1, c0: 0, rows: [['학년도', '2026', '학기', '2'], head, ['2', 'A', '국어1', '209', '김']] } });
    const plan: INyPlan = {
      year: 2027,
      schedule: {
        ref: SREF,
        sheets: [{ kind: 'course', sheet: '담당 수업', header: head, rows: [['2', 'A', '국어1', '210', '이']], labels: [{ label: '학년도', value: '2027' }, { label: '학기', value: '1' }] }],
        expect: {}
      }
    };
    const r = await run(f, plan);
    expect(r.error).toBeUndefined();
    expect(f.cells['담당 수업']['1,1'].v).toBe(2027);
    expect(f.cells['담당 수업']['1,3'].v).toBe(1);
  });

  it('학년도 칸을 못 찾으면 바꾸지 않고 알린다', async () => {
    const head = ['학년', '블록', '이동반', '개설강의실', '교사'];
    const f = fake({ '담당 수업': { r0: 1, c0: 0, rows: [head, ['2', 'A', '국어1', '209', '김']] } });
    const r = await run(f, {
      year: 2027,
      schedule: { ref: SREF, sheets: [{ kind: 'course', sheet: '담당 수업', header: head, rows: [['2', 'A', '국어1', '210', '이']], labels: [{ label: '학년도', value: '2027' }] }], expect: {} }
    });
    expect(r.ok).toBe(true);
    expect(r.warnings.join(' ')).toContain("'학년도' 칸을 찾지 못해");
  });

  it('보호(암호 없음)된 시트는 풀고 쓴 뒤 다시 건다', async () => {
    const f = fake(sheetHr2(), { protect: 'plain' });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(true);
    expect(f.calls.some((c) => /protection\/unprotect/.test(c))).toBe(true);
    expect(f.calls.some((c) => /protection\/protect$/.test(c))).toBe(true);
  });

  it('보호를 다시 걸지 못하면 알린다', async () => {
    const f = fake(sheetHr2(), { protect: 'plain', reprotectFails: true });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(true);
    expect(r.warnings.join(' ')).toContain('시트 보호를 다시 걸지 못했습니다');
  });

  it('여러 시트를 차례로 바꾼다', async () => {
    const SH = ['학년', '반', '번호', '이름', '계정'];
    const f = fake({ ...sheetHr2(), 학생: { r0: 1, c0: 0, rows: [SH, ['1', '1', '1', '가', 'g@s']] } });
    const r = await run(f, {
      year: 2027,
      roster: {
        ref: REF,
        sheets: [
          { kind: 'homeroom', sheet: '반·담임', header: HEAD, rows: ROWS2 },
          { kind: 'student', sheet: '학생', header: SH, rows: [['1', '1', '1', '나', 'n@s'], ['1', '1', '2', '다', 'd@s']] }
        ],
        expect: { homerooms: 2, students: 2 }
      }
    });
    expect(r.error).toBeUndefined();
    expect(r.history!.parts).toEqual(['담임 명단', '학생 명단']);
  });

  it('PATCH가 잠깐 잠겨도(423) 다시 해서 끝낸다', async () => {
    const f = fake(sheetHr2(), { lockPatch: 2 });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(true);
    expect(f.calls.filter((c) => c.indexOf('PATCH') === 0).length).toBe(3);
  });
});

describe('새 학년도 바꾸기: 쓰기 전에 멈추는 경우(파일 그대로)', () => {
  const noWrites = (calls: string[]): boolean => !calls.some((c) => /^(PATCH|REPLACE)/.test(c) || /\/clear/.test(c));

  it('미리 본 뒤 파일이 바뀌었으면(eTag 다름) 아무것도 쓰지 않는다', async () => {
    const f = fake(sheetHr(), { eTag: '9' });
    const r = await run(f, planHr([['1', '1', '최새', '']], 1));
    expect(r.ok).toBe(false);
    expect(r.error).toContain('바뀌었습니다');
    expect(noWrites(f.calls)).toBe(true);
    expect(f.calls.some((c) => c.indexOf('BACKUP') === 0)).toBe(false);
  });

  it('eTag가 없으면 비교할 수 없으니 막는다', async () => {
    const f = fake(sheetHr());
    const r = await run(f, planHr([['1', '1', '최새', '']], 1, ''));
    expect(r.ok).toBe(false);
    expect(noWrites(f.calls)).toBe(true);
  });

  it('중간 기록을 남기지 못하면 시작하지 않는다', async () => {
    const f = fake(sheetHr());
    const r = await run(f, planHr([['1', '1', '최새', '']], 1), {
      save: async () => {
        throw new Error('설정 저장 실패');
      }
    });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('아무것도 바꾸지 않음');
    expect(noWrites(f.calls)).toBe(true);
    expect(r.restored).toBeFalsy();
  });

  it('보관본을 만들지 못하면 시작하지 않고 기록도 남기지 않는다', async () => {
    const f = fake(sheetHr2(), { failBackup: true });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(noWrites(f.calls)).toBe(true);
    expect(r.history).toBeUndefined();
  });

  it('암호로 보호된 시트는 안내하고, 파일을 덮어쓰지 않으며, 되돌리기 대상도 아니다', async () => {
    const f = fake(sheetHr2(), { protect: 'password' });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(r.error).toContain('암호로 보호');
    expect(noWrites(f.calls)).toBe(true);
    expect(r.history!.status).toBe('failed');
    expect(r.history!.restored).toBe(true);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('그사이 머리글을 바꿨으면 쓰지 않는다', async () => {
    const f = fake({ '반·담임': { r0: 1, c0: 0, rows: [['학년', '반', '담임', '메일'], ['1', '1', '김옛', 'a@s']] } });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(r.error).toContain('머리글이 미리 볼 때와 다릅니다');
    expect(noWrites(f.calls)).toBe(true);
  });

  it('머리글 줄이 없어졌으면 쓰지 않는다', async () => {
    const f = fake({ '반·담임': { r0: 1, c0: 0, rows: [['아무것도'], ['없음']] } });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(r.error).toContain('머리글을 찾지 못했습니다');
    expect(noWrites(f.calls)).toBe(true);
  });

  it('시트가 없어졌으면 쓰지 않는다', async () => {
    const f = fake({ 다른시트: { r0: 1, c0: 0, rows: [HEAD] } });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(noWrites(f.calls)).toBe(true);
  });

  it('시간표가 계속 잠겨 있으면 실패하고 명단은 건드리지 않는다(시간표를 먼저 바꿈)', async () => {
    const f = fake(sheetHr2(), { lockReplace: 100, files: { s: await teacherBook() } });
    const r = await run(f, { ...planHr(ROWS2, 2), schedule: { ref: SREF, buf: await scheduleBook(['김가'], ['1-1']), expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(patches(f.calls)).toEqual([]);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });
});

describe('새 학년도 바꾸기: 쓰다가 실패하면 자동 복구', () => {
  it('다시 읽은 수가 다르면 그 파일만 보관본으로 되돌린다', async () => {
    const f = fake(sheetHr());
    const r = await run(f, planHr([['1', '1', '최새', '']], 5));
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(true);
    expect(f.calls.filter((c) => c.indexOf('REPLACE') === 0)).toEqual(['REPLACE f']);
    expect(r.history!.status).toBe('failed');
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('다시 읽은 값이 쓴 것과 다르면(열 어긋남 등) 되돌린다', async () => {
    const f = fake(sheetHr2(), { corrupt: { sheet: '반·담임', key: '2,2', v: '엉뚱' } });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(r.error).toContain("'담임' 칸이 쓴 값과 다릅니다");
    expect(r.restored).toBe(true);
  });

  it('자동 복구도 못 하면 되돌리기 단추가 남는다', async () => {
    const f = fake(sheetHr(), { lockReplace: 100 });
    const r = await run(f, planHr([['1', '1', '최새', '']], 5));
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(false);
    expect(r.warnings.join(' ')).toContain('자동으로 되돌리지 못했습니다');
    expect(rollbackTarget([r.history!])).toBe(r.history);
  });

  it('복구할 때 잠깐 잠겨 있으면 다시 해서 되돌린다', async () => {
    const f = fake(sheetHr(), { lockReplace: 2 });
    const r = await run(f, planHr([['1', '1', '최새', '']], 5));
    expect(r.restored).toBe(true);
    expect(f.calls.filter((c) => c === 'REPLACE f').length).toBe(3);
  });

  it('두 번째 묶음 쓰기가 실패하면(400) 파일을 되돌린다', async () => {
    const f = fake(sheetHr2(), { failPatch: { at: 2, status: 400 } });
    const rows: string[][] = [];
    for (let i = 0; i < 450; i++) rows.push(['1', String((i % 20) + 1), `t${i}`, '']);
    const r = await run(f, planHr(rows, 450));
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(true);
    expect(f.calls.filter((c) => c === 'REPLACE f').length).toBe(1);
  });

  it('두 번째 시트에서 실패해도 파일은 한 번만 되돌린다', async () => {
    const SH = ['학년', '반', '번호', '이름', '계정'];
    const f = fake({ ...sheetHr2(), 학생: { r0: 1, c0: 0, rows: [['다른', '머리글'], ['x']] } });
    const r = await run(f, {
      year: 2027,
      roster: {
        ref: REF,
        sheets: [
          { kind: 'homeroom', sheet: '반·담임', header: HEAD, rows: ROWS2 },
          { kind: 'student', sheet: '학생', header: SH, rows: [['1', '1', '1', '나', 'n@s']] }
        ],
        expect: { homerooms: 2, students: 1 }
      }
    });
    expect(r.ok).toBe(false);
    expect(f.calls.filter((c) => c === 'REPLACE f').length).toBe(1);
  });

  it('명단에서 실패하면 먼저 바꾼 시간표도 되돌린다', async () => {
    const buf = await scheduleBook(['김가'], ['1-1']);
    const f = fake(sheetHr2(), { files: { s: await teacherBook() } });
    const r = await run(f, { ...planHr(ROWS2, 9), schedule: { ref: SREF, buf, expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(f.calls.filter((c) => c.indexOf('REPLACE') === 0).sort()).toEqual(['REPLACE f', 'REPLACE s', 'REPLACE s']);
  });

  it('바꾼 시간표를 다시 읽은 수가 다르면 시간표를 되돌린다', async () => {
    const buf = await scheduleBook(['김가', '이나'], ['1-1']);
    const f = fake({}, { files: { s: await teacherBook() } });
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf, expect: { teachers: 3, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('교사 2명');
    expect(f.calls.filter((c) => c === 'REPLACE s').length).toBe(2);
  });

  it('같은 파일 담당 수업 시트를 바꾼 뒤 시간표 격자가 달라졌으면 되돌린다(검토 3회차 Z7)', async () => {
    const head = ['학년', '블록', '이동반', '개설강의실', '교사'];
    const buf = await scheduleBook(['김가', '이나'], ['1-1']);
    const old = await teacherBook();
    const ok = fake({ '담당 수업': { r0: 1, c0: 0, rows: [['학년도', '2026', '학기', '2'], head, ['2', 'A', '국어1', '209', '김']] } }, { files: { s: old } });
    const plan = (): INyPlan => ({
      year: 2027,
      schedule: {
        ref: SREF,
        buf,
        expect: { teachers: 2, classes: 1 },
        sheets: [{ kind: 'course', sheet: '담당 수업', header: head, rows: [['2', 'A', '국어1', '210', '이']], labels: [{ label: '학년도', value: '2027' }, { label: '학기', value: '1' }] }]
      }
    });
    const r0 = await run(ok, plan());
    expect(r0.error).toBeUndefined();
    expect(r0.done.join(' ')).toContain('교사 2명');
    // 담당 수업 칸을 쓰는 동안 파일이 옛 격자로 돌아간 경우
    const f = fake(
      { '담당 수업': { r0: 1, c0: 0, rows: [['학년도', '2026', '학기', '2'], head, ['2', 'A', '국어1', '209', '김']] } },
      { files: { s: old }, afterFirstPatch: () => (f.files.s = old) }
    );
    const r = await run(f, plan());
    expect(r.ok).toBe(false);
    expect(r.error).toContain('담당 수업 시트를 바꾼 뒤');
    expect(r.error).toContain('교사 1명');
    expect(r.restored).toBe(true);
  });

  it('시간표가 잠깐 잠겨도 다시 해서 바꾼다', async () => {
    const buf = await scheduleBook(['김가'], ['1-1']);
    const f = fake({}, { lockReplace: 2, files: { s: await teacherBook() } });
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf, expect: { teachers: 1, classes: 1 } } });
    expect(r.error).toBeUndefined();
    expect(r.history!.parts).toEqual(['시간표']);
  });
});

describe('새 학년도 바꾸기: 동아리·학생 상세·이어받기', () => {
  it('동아리 저장이 실패해도 명단 결과는 그대로 두고 알린다', async () => {
    const f = fake(sheetHr2(), { failClub: true });
    const r = await run(f, { ...planHr(ROWS2, 2), clubList: [['축구부', '김', '', '운동장']], clubMembers: [['10101', '가', '축구부']] });
    expect(r.ok).toBe(true);
    expect(r.warnings.join(' ')).toContain('동아리 목록을 저장하지 못했습니다');
    expect(r.warnings.join(' ')).toContain('학생 동아리 편성을 저장하지 못했습니다');
  });

  it('동아리만 올려도 저장하고, 보관본이 없으니 되돌리기 대상이 아니다', async () => {
    const f = fake({});
    const r = await run(f, { year: 2027, clubList: [['축구부', '김', '', '운동장']], clubMembers: [['10101', '가', '축구부']] });
    expect(r.ok).toBe(true);
    expect(f.calls.some((c) => c.indexOf('UPLOAD 설정/우리 반/2027학년도/동아리 목록.xlsx') === 0)).toBe(true);
    expect(f.calls.some((c) => c.indexOf('UPLOAD 설정/우리 반/2027학년도/학생 동아리 편성.xlsx') === 0)).toBe(true);
    expect(f.calls.some((c) => c.indexOf('UPLOAD 설정/우리 반/2027학년도/동아리 편성.xlsx') === 0)).toBe(false);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('지금 명단 학년도의 동아리 편성은 학생 통합 자료 학생 시트 동아리 칸에 쓰고 설정 폴더 파일은 만들지 않는다', async () => {
    const y = currentSchoolYear();
    const head = ['학번', '학년', '반', '번호', '이름', '계정', '동아리', '비고'];
    const f = fake({ 학생: { r0: 1, c0: 0, rows: [head, ['10101', '1', '1', '1', '가', '', '', ''], ['10102', '1', '1', '2', '나', '', '독서부', '전입']] } }, { ids: true });
    const r = await run(f, { year: y, clubMembers: [['10101', '가', '축구부'], ['30101', '없음', '축구부']] });
    expect(r.ok).toBe(true);
    expect(f.cells['학생']['2,6'].v).toBe('축구부');
    // 편성에 없는 학생 동아리 칸은 비우고, 비고는 그대로
    expect(f.cells['학생']['3,6']).toBeUndefined();
    expect(f.cells['학생']['3,7'].v).toBe('전입');
    expect(f.calls.some((c) => c.indexOf(`UPLOAD 설정/우리 반/${y}학년도/학생 동아리 편성.xlsx`) === 0)).toBe(false);
    expect(r.warnings.join(' ')).toContain('30101');
  });

  it('학생 명단과 함께 올려 학생 시트에 동아리를 넣었으면 따로 쓰지 않는다', async () => {
    const f = fake(sheetHr2());
    const r = await run(f, { ...planHr(ROWS2, 2), clubMembers: [['10101', '가', '축구부']], clubsInStudent: true });
    // 이 계획에는 학생 명단이 없어 동아리 칸도 넣지 못했다고 알린다
    expect(r.warnings.join(' ')).toContain('학생 동아리 편성을 저장하지 못했습니다');
    expect(f.calls.some((c) => c.indexOf('학생 동아리 편성.xlsx') >= 0)).toBe(false);
  });

  it("'우리 반' 기능이 없으면 생년월일·전화번호를 어디에도 쓰지 않고 알린다", async () => {
    const f = fake({});
    const r = await run(f, { year: 2027, details: [{ grade: 1, cls: 1, rows: [['1', '1', '1', '가', '10101', '', '2010.03.03.', '010-1234-5678', '', '']] }] });
    expect(r.warnings.join(' ')).toContain('저장하지 않았습니다');
    expect(f.calls.filter((c) => /UPLOAD|PATCH|REPLACE/.test(c))).toEqual([]);
  });

  it('학생 상세는 반마다 쓰고, 한 반이 실패해도 다른 반은 저장한다', async () => {
    const got: string[] = [];
    setDetailWriter(async (_y, g, c) => {
      if (c === 2) throw new Error('권한');
      got.push(`${g}-${c}`);
    });
    const f = fake({});
    const r = await run(f, { year: 2027, details: [{ grade: 1, cls: 1, rows: [] }, { grade: 1, cls: 2, rows: [] }, { grade: 1, cls: 3, rows: [] }] });
    expect(got).toEqual(['1-1', '1-3']);
    expect(r.warnings.join(' ')).toContain('1-2 학생 상세를 저장하지 못했습니다');
    expect(r.done.join(' ')).toContain('2개 반');
  });

  it('담임이 적은 비고를 이어받지 못한 학생이 있으면 수를 알린다(R2G-3)', async () => {
    setDetailWriter(async (_y, _g, c) => (c === 3 ? undefined : { lost: c }));
    const details = [1, 2, 3].map((cls) => ({ grade: 1, cls, rows: [] }));
    const r = await run(fake({}), { year: 2027, details });
    expect(r.warnings.join(' ')).toContain('학생 3명은 반이나 이름이 바뀌었거나');
    setDetailWriter(async () => ({ lost: undefined }));
    expect((await run(fake({}), { year: 2027, details })).warnings.join(' ')).not.toContain('비고를 이어받지');
  });

  it('끝나지 않은 앞 바꾸기가 있으면 그때 보관본을 되돌리기 기준으로 이어받는다', async () => {
    const carry: INyHistory = {
      at: 'x',
      by: '나',
      year: 2027,
      parts: [],
      status: 'running',
      backups: [{ kind: 'roster', driveId: 'd', id: 'old', name: '명단(앞).xlsx', webUrl: 'u', target: { driveId: 'd', id: 'f', name: '대진고 학생 통합 자료.xlsx', webUrl: 'u' } }]
    };
    const f = fake(sheetHr2());
    const r = await run(f, planHr(ROWS2, 2), { carry });
    expect(r.ok).toBe(true);
    expect(r.history!.backups[0].id).toBe('old');
    expect(r.history!.backups[0].carriedFrom).toContain('대진고 학생 통합 자료(2027학년도 바꾸기 전');
  });

  it('끝난 앞 기록은 이어받지 않는다', async () => {
    const carry: INyHistory = {
      at: 'x',
      by: '나',
      year: 2027,
      parts: [],
      status: 'done',
      backups: [{ kind: 'roster', driveId: 'd', id: 'old', name: '앞', webUrl: 'u', target: { driveId: 'd', id: 'f', name: '대진고 학생 통합 자료.xlsx', webUrl: 'u' } }]
    };
    const r = await run(fake(sheetHr2()), planHr(ROWS2, 2), { carry: carryFrom([carry]) });
    expect(r.history!.backups[0].id).not.toBe('old');
  });
});

const jsonBuf = (o: unknown): ArrayBuffer => {
  const b = Buffer.from(JSON.stringify(o), 'utf8');
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
};
const bufJson = (b: ArrayBuffer): { members: { id: string; club: string }[] } => JSON.parse(Buffer.from(b).toString('utf8'));

describe('같은 학년도 동아리만 다시 올리기(검토 4회차 D2·D3)', () => {
  const head = ['학번', '학년', '반', '번호', '이름', '계정', '동아리', '비고'];
  const students = (): Sheets => ({ 학생: { r0: 1, c0: 0, rows: [head, ['10101', '1', '1', '1', '가', '', '독서부', ''], ['10102', '1', '1', '2', '나', '', '미술부', '']] } });

  it('줄이 없는 학생은 올린 값으로 대기에 두고(같은 학번은 바꾸고, 올리지 않은 학번은 뺌) 명단·대기를 보관해 되돌리면 둘 다 돌아간다', async () => {
    const y = currentSchoolYear();
    const qRel = `우리 반/${y}학년도/동아리 대기.json`;
    const prev = { members: [{ id: '30101', name: '다', club: '독서부' }, { id: '30102', name: '라', club: '미술부' }] };
    const f = fake(students(), { ids: true, settingsFiles: { [qRel]: jsonBuf(prev) } });
    const r = await run(f, { year: y, clubMembers: [['10101', '가', '축구부'], ['30101', '다', '축구부']] });
    expect(r.ok).toBe(true);
    expect(f.cells['학생']['2,6'].v).toBe('축구부');
    expect(f.cells['학생']['3,6']).toBeUndefined();
    const qid = f.settings[qRel];
    expect(bufJson(f.files[qid]).members).toEqual([{ id: '30101', name: '다', club: '축구부' }]);
    // 학생 통합 자료와 대기를 함께 보관해 되돌리기 대상이 된다
    const h = r.history!;
    expect(h.backups.length).toBe(1);
    expect(h.backups[0].kind).toBe('roster');
    expect(h.backups[0].queue && h.backups[0].queue.backupId).toBeDefined();
    expect(rollbackTarget([h])).toBeDefined();
    const back = await rollback(f.graph, h);
    expect(back.warnings).toEqual([]);
    expect(bufJson(f.files[qid]).members.map((m) => `${m.id}:${m.club}`)).toEqual(['30101:독서부', '30102:미술부']);
  });

  it('대기 파일이 없었으면 되돌릴 때 대기를 비운다', async () => {
    const y = currentSchoolYear();
    const f = fake(students(), { ids: true });
    const r = await run(f, { year: y, clubMembers: [['30101', '다', '축구부']] });
    expect(r.ok).toBe(true);
    const qid = f.settings[`우리 반/${y}학년도/동아리 대기.json`];
    expect(bufJson(f.files[qid]).members.map((m) => m.id)).toEqual(['30101']);
    const q = r.history!.backups[0].queue!;
    expect(q.backupId).toBeUndefined();
    await rollback(f.graph, r.history!);
    expect(bufJson(f.files[qid]).members).toEqual([]);
  });

  it('대기 파일이 깨져 읽지 못하면 아무것도 바꾸지 않고 멈춘다', async () => {
    const y = currentSchoolYear();
    const bad = Buffer.from('{깨짐', 'utf8');
    const f = fake(students(), { ids: true, settingsFiles: { [`우리 반/${y}학년도/동아리 대기.json`]: bad.buffer.slice(bad.byteOffset, bad.byteOffset + bad.byteLength) as ArrayBuffer } });
    const r = await run(f, { year: y, clubMembers: [['10101', '가', '축구부']] });
    expect(r.ok).toBe(false);
    expect(r.warnings.concat(r.error ? [r.error] : []).join(' ')).toContain('아무것도 바꾸지 않았습니다');
    expect(f.cells['학생']['2,6'].v).toBe('독서부');
    expect(f.calls.filter((c) => /PATCH|REPLACE/.test(c))).toEqual([]);
  });
});

describe('retryOnce(검토 4회차 D3)', () => {
  it('한 번 실패하면 한 번 더 하고, 두 번 실패하면 오류를 낸다', async () => {
    let n = 0;
    await expect(
      retryOnce(async () => {
        n++;
        if (n === 1) throw new Error('잠깐');
        return 'ok';
      })
    ).resolves.toBe('ok');
    let m = 0;
    await expect(
      retryOnce(async () => {
        m++;
        throw new Error(`실패${m}`);
      })
    ).rejects.toThrow('실패2');
    expect(m).toBe(2);
  });
});

describe('새 학년도: 되돌리기', () => {
  const B = { kind: 'roster' as const, driveId: 'd', id: 'b', name: '보관.xlsx', webUrl: 'u', target: { driveId: 'd', id: 'f', name: '대진고 학생 통합 자료.xlsx', webUrl: 'u' }, afterETag: '1', afterAt: '2027-03-01T00:00:00Z' };
  const h = (x: Partial<INyHistory> = {}): INyHistory => ({ at: '2027-03-01T00:00:00Z', by: '나', year: 2027, parts: ['담임 명단'], status: 'done', backups: [{ ...B }], ...x });

  it('파일을 바꾼 가장 최근 기록 하나만 되돌릴 수 있다', () => {
    expect(rollbackTarget([])).toBeUndefined();
    expect(rollbackTarget([h()])).toBeDefined();
    expect(rollbackTarget([h({ status: 'running' })])).toBeDefined();
    expect(rollbackTarget([h({ rolledBackAt: 'x' })])).toBeUndefined();
  });

  it('나중에 동아리만 올린 기록은 건너뛰고 앞 기록을 되돌린다', () => {
    const first = h();
    expect(rollbackTarget([h({ backups: [], parts: ['동아리'] }), first])).toBe(first);
  });

  it('나중에 실패했지만 자동 복구된 기록은 건너뛴다', () => {
    const first = h();
    expect(rollbackTarget([h({ status: 'failed', restored: true }), first])).toBe(first);
  });

  it('실패했는데 복구를 못 한 기록은 되돌리기 대상이다', () => {
    const bad = h({ status: 'failed', restored: false });
    expect(rollbackTarget([bad, h()])).toBe(bad);
  });

  it('가장 최근 바꾸기를 이미 되돌렸으면 더 앞 것은 되돌리지 않는다', () => {
    expect(rollbackTarget([h({ rolledBackAt: 'x' }), h()])).toBeUndefined();
  });

  it('바꾼 뒤 고친 파일을 알려 준다', async () => {
    expect(await changedSince(fake(sheetHr()).graph, h())).toEqual([]);
    const c = await changedSince(fake(sheetHr(), { eTag: '2', modifiedAt: '2027-03-05T00:00:00Z', modifiedBy: '김선생' }).graph, h());
    expect(c).toEqual([{ name: '대진고 학생 통합 자료.xlsx', when: '2027-03-05T00:00:00Z', by: '김선생' }]);
  });

  it('바꾼 직후 몇 분 안의 변경은 엑셀 자동 저장으로 보고 경고하지 않는다', async () => {
    expect(await changedSince(fake(sheetHr(), { eTag: '2', modifiedAt: '2027-03-01T00:01:00Z' }).graph, h())).toEqual([]);
  });

  it('바꾼 직후 eTag를 모르면 고친 것으로 본다', async () => {
    expect((await changedSince(fake(sheetHr()).graph, h({ backups: [{ ...B, afterETag: undefined }] }))).length).toBe(1);
  });

  it('지금 내용을 보관한 뒤 되돌리고, 되돌린 파일에 표시한다', async () => {
    const f = fake(sheetHr());
    const r = await rollback(f.graph, h());
    expect(r.warnings).toEqual([]);
    expect(f.calls.some((c) => c.indexOf('BACKUP 보관/대진고 학생 통합 자료(되돌리기 전') === 0)).toBe(true);
    expect(f.calls.filter((c) => c.indexOf('REPLACE') === 0).length).toBe(1);
    expect(r.history.rolledBackAt).toBeDefined();
    expect(r.history.backups[0].rolledBackAt).toBeDefined();
    expect(rollbackTarget([r.history])).toBeUndefined();
  });

  it('되돌릴 때 잠깐 잠겨 있으면 다시 해서 되돌린다', async () => {
    const r = await rollback(fake(sheetHr(), { lockReplace: 2 }).graph, h());
    expect(r.warnings).toEqual([]);
    expect(r.history.rolledBackAt).toBeDefined();
  });

  it('되돌리지 못하면 표시하지 않아 다시 누를 수 있다', async () => {
    const r = await rollback(fake(sheetHr(), { lockReplace: 100 }).graph, h());
    expect(r.warnings.length).toBe(1);
    expect(r.history.rolledBackAt).toBeUndefined();
    expect(rollbackTarget([r.history])).toBeDefined();
  });

  it('보관본이 지워졌으면(404) 버전 기록을 안내한다', async () => {
    const r = await rollback(fake(sheetHr(), { backup404: true }).graph, h());
    expect(r.warnings[0]).toContain('보관본을 찾지 못했습니다');
  });

  it('두 파일 중 하나만 되돌렸으면 남은 것만 다시 되돌린다', async () => {
    const two = h({ backups: [{ ...B, rolledBackAt: 'x' }, { ...B, kind: 'schedule', id: 'b2', target: { ...B.target, id: 's' } }] });
    const f1 = fake(sheetHr(), { lockReplace: 100 });
    const r = await rollback(f1.graph, two);
    expect(r.history.backups[0].rolledBackAt).toBe('x');
    expect(r.history.backups[1].rolledBackAt).toBeUndefined();
    expect(f1.calls.filter((c) => c === 'REPLACE f').length).toBe(0);
    const r2 = await rollback(fake(sheetHr()).graph, r.history);
    expect(r2.history.rolledBackAt).toBeDefined();
  });
});

describe('새 학년도: 잠김 다시 하기·테스트 주소·파일 찾기', () => {
  it('잠김이 아닌 오류는 바로 멈춘다', async () => {
    let n = 0;
    await expect(
      retryLocked(async () => {
        n++;
        throw status(403);
      })
    ).rejects.toBeDefined();
    expect(n).toBe(1);
  });

  it('계속 잠겨 있으면 정해진 횟수만 해 보고 멈춘다', async () => {
    let n = 0;
    const waits: number[] = [];
    await expect(
      retryLocked(
        async () => {
          n++;
          throw status(423);
        },
        (i) => waits.push(i)
      )
    ).rejects.toBeDefined();
    expect(n).toBe(nyTiming.retryMs.length + 1);
    expect(waits).toEqual([1, 2, 3, 4]);
  });

  it('운영 주소에서는 막지 않는다', () => {
    expect(testBlocked([{ ...REF, path: '/교육정보부/명단.xlsx' }])).toBeUndefined();
  });

  it("테스트 주소에서는 '(테스트)' 폴더 밖 파일을 바꾸지 못하게 미리 막는다", () => {
    setAppEnv('test');
    expect(testBlocked([{ ...REF, path: '/교육정보부/명단.xlsx' }])).toContain('대진고 학생 통합 자료.xlsx');
    expect(testBlocked([{ ...REF, path: '/새학년(테스트)/명단.xlsx' }])).toBeUndefined();
    expect(testBlocked([{ ...REF, path: undefined }])).toBeDefined();
    expect(testBlocked([undefined])).toBeUndefined();
  });

  it('파일 위치(경로)를 읽어 둔다', async () => {
    const f = fake(sheetHr(), { parentPath: '/drives/d/root:/%EA%B0%80(%ED%85%8C%EC%8A%A4%ED%8A%B8)' });
    const ref = await fileRef(f.graph, DEFAULT_CONFIG, DATA as Pick<IAppData, 'rosterDriveId' | 'settings'>, 'roster');
    expect(ref.path).toBe('/가(테스트)/대진고 학생 통합 자료.xlsx');
    expect(ref.eTag).toBe('1');
  });
});

describe('새 학년도 3회차: 이어받기·적용 뒤 오류·값 모양', () => {
  const B = { kind: 'roster' as const, driveId: 'd', id: 'old', name: '명단(앞).xlsx', webUrl: 'u', target: { driveId: 'd', id: 'f', name: '대진고 학생 통합 자료.xlsx', webUrl: 'u' } };
  const running = (at: string, x: Partial<INyHistory> = {}): INyHistory => ({ at, by: '나', year: 2027, parts: [], status: 'running', backups: [{ ...B }], ...x });

  it('하루 안의 끝나지 않은 기록만 이어받는다', () => {
    const now = Date.parse('2027-03-01T12:00:00Z');
    expect(carryFrom([running('2027-03-01T09:00:00Z')], now)).toBeDefined();
    expect(carryFrom([running('2027-02-27T09:00:00Z')], now)).toBeUndefined();
    expect(carryFrom([running('2027-03-01T09:00:00Z', { rolledBackAt: 'x' })], now)).toBeUndefined();
    expect(carryFrom([running('2027-03-01T09:00:00Z', { status: 'done' })], now)).toBeUndefined();
  });

  it('그 뒤 실패해 자동 복구된 기록이 있어도 끝나지 않은 기록을 이어받는다', () => {
    const now = Date.parse('2027-03-01T12:00:00Z');
    const r = running('2027-03-01T09:00:00Z');
    expect(carryFrom([running('2027-03-01T10:00:00Z', { status: 'failed', restored: true }), r], now)).toBe(r);
  });

  it('이어받은 실행이 실패하면 앞 보관본 내용(진짜 원본)으로 복구하고 기록을 남긴다', async () => {
    const orig = new ArrayBuffer(3);
    const f = fake(sheetHr2(), { files: { old: orig } });
    const r = await run(f, planHr(ROWS2, 9), { carry: running('2027-03-01T09:00:00Z') });
    expect(r.ok).toBe(false);
    expect(f.files.f).toBe(orig);
    expect(r.history!.carriedAt).toBe('2027-03-01T09:00:00Z');
  });

  it('앞 보관본이 지워졌으면 이어받지 않고 알린다', async () => {
    const f = fake(sheetHr2(), { missing: ['old'] });
    const r = await run(f, planHr(ROWS2, 2), { carry: running('2027-03-01T09:00:00Z') });
    expect(r.ok).toBe(true);
    expect(r.history!.backups[0].id).not.toBe('old');
    expect(r.warnings.join(' ')).toContain('찾지 못해');
  });

  it('시간표 PUT이 서버에는 적용됐는데 오류(500)로 돌아오면 복구 대상으로 보고 되돌린다', async () => {
    const f = fake({}, { replace500: 100, files: { s: await teacherBook() } });
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf: await scheduleBook(['김가'], ['1-1']), expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(false);
    expect(rollbackTarget([r.history!])).toBe(r.history);
  });

  it('시간표 PUT이 거절(403)되면 바뀐 것이 없으니 되돌리지 않는다', async () => {
    const f = fake({}, { files: { s: await teacherBook() } });
    (f.graph as unknown as { replaceContent: () => Promise<void> }).replaceContent = async () => {
      f.calls.push('REPLACE s');
      throw status(403);
    };
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf: await scheduleBook(['김가'], ['1-1']), expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(f.calls.filter((c) => c === 'REPLACE s').length).toBe(1);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('꼭 맞아야 하지 않는 열만 엑셀이 모양을 바꿨으면 실패가 아니라 알림', async () => {
    const H5 = ['학년', '반', '담임', '담임 이메일', '비고'];
    const f = fake({ '반·담임': { r0: 1, c0: 0, rows: [H5, ['1', '1', '김옛', 'a@s', '']] } }, { corrupt: { sheet: '반·담임', key: '2,4', v: '46085' } });
    const r = await run(f, { year: 2027, roster: { ref: REF, sheets: [{ kind: 'homeroom', sheet: '반·담임', header: H5, rows: [['1', '1', '최새', 'x@s', '3월 4일']] }], expect: { homerooms: 1 } } });
    expect(r.ok).toBe(true);
    expect(r.warnings.join(' ')).toContain("'비고' 열에서 엑셀이 값 모양을 바꾼 칸");
  });

  it('꼭 맞아야 하는 열이 다르면 실패하되, 오류 문구에 학생·교사 값은 넣지 않는다', async () => {
    const f = fake(sheetHr2(), { corrupt: { sheet: '반·담임', key: '2,2', v: '엉뚱' } });
    const r = await run(f, planHr(ROWS2, 2));
    expect(r.ok).toBe(false);
    expect(r.error).toContain("'담임' 칸이 쓴 값과 다릅니다");
    expect(r.error).not.toContain('최새');
    expect(r.error).not.toContain('엉뚱');
  });

  it("'2026학년도 2학기 이동반 편성'처럼 한 칸에 적힌 학년도·학기도 바꾼다", async () => {
    const head = ['학년', '블록', '이동반', '개설강의실', '교사'];
    const f = fake({ '담당 수업': { r0: 1, c0: 0, rows: [['2026학년도 2학기 이동반 편성'], head, ['2', 'A', '국어1', '209', '김']] } });
    const r = await run(f, {
      year: 2027,
      schedule: {
        ref: SREF,
        sheets: [{ kind: 'course', sheet: '담당 수업', header: head, rows: [['2', 'A', '국어1', '210', '이']], labels: [{ label: '학년도', value: '2027' }, { label: '학기', value: '1' }] }],
        expect: {}
      }
    });
    expect(r.error).toBeUndefined();
    expect(f.cells['담당 수업']['1,0'].v).toBe('2027학년도 1학기 이동반 편성');
    expect(r.warnings.join(' ')).not.toContain('찾지 못해');
  });

  it('학년도 값 칸이 수식이면 덮어쓰지 않고 알린다', async () => {
    const head = ['학년', '블록', '이동반', '개설강의실', '교사'];
    const f = fake({ '담당 수업': { r0: 1, c0: 0, rows: [['학년도', { v: 2026, f: '=YEAR(TODAY())' }], head, ['2', 'A', '국어1', '209', '김']] } });
    const r = await run(f, {
      year: 2027,
      schedule: { ref: SREF, sheets: [{ kind: 'course', sheet: '담당 수업', header: head, rows: [['2', 'A', '국어1', '210', '이']], labels: [{ label: '학년도', value: '2027' }] }], expect: {} }
    });
    expect(r.error).toBeUndefined();
    expect(f.cells['담당 수업']['1,1'].f).toBe('=YEAR(TODAY())');
    expect(r.warnings.join(' ')).toContain('수식이라 그대로');
  });

  it('바꾼 직후라도 다른 사람이 고쳤으면 되돌리기 전에 알린다', async () => {
    const h: INyHistory = {
      at: '2027-03-01T00:00:00Z',
      by: '나',
      year: 2027,
      parts: [],
      status: 'done',
      backups: [{ ...B, id: 'b', afterETag: '1', afterAt: '2027-03-01T00:00:00Z' }]
    };
    const c = await changedSince(fake(sheetHr(), { eTag: '2', modifiedAt: '2027-03-01T00:01:00Z', modifiedBy: '김선생' }).graph, h);
    expect(c.length).toBe(1);
  });

  it('412는 기다려도 풀리지 않으니 다시 하지 않는다', async () => {
    let n = 0;
    await expect(
      retryLocked(async () => {
        n++;
        throw status(412);
      })
    ).rejects.toBeDefined();
    expect(n).toBe(1);
  });

  it('테스트 주소: 경로가 없으면 위 폴더를 따라 올라가 (테스트) 폴더를 찾는다', async () => {
    setAppEnv('test');
    const f = fake(sheetHr(), { parents: { p: { name: '명단', parent: 'q' }, q: { name: '새 학년(테스트)', parent: 'r' } } });
    const ref = await fileRef(f.graph, DEFAULT_CONFIG, DATA as Pick<IAppData, 'rosterDriveId' | 'settings'>, 'roster');
    expect(ref.marked).toBe(true);
    expect(testBlocked([ref])).toBeUndefined();
  });

  it('테스트 주소: 위 폴더를 읽지 못하면 확인하지 못했다고 알린다', async () => {
    setAppEnv('test');
    const f = fake(sheetHr(), { parents: { p: { name: '명단' } } });
    const ref = await fileRef(f.graph, DEFAULT_CONFIG, DATA as Pick<IAppData, 'rosterDriveId' | 'settings'>, 'roster');
    expect(ref.marked).toBe(false);
    expect(testBlocked([{ ...ref, marked: 'unknown' }])).toContain('확인하지 못했습니다');
  });

  it('폴더 이름에 %가 있어도 파일 찾기가 실패하지 않는다', async () => {
    const f = fake(sheetHr(), { parentPath: '/drives/d/root:/출석률 100%' });
    const ref = await fileRef(f.graph, DEFAULT_CONFIG, DATA as Pick<IAppData, 'rosterDriveId' | 'settings'>, 'roster');
    expect(ref.path).toBe('/출석률 100%/대진고 학생 통합 자료.xlsx');
  });
});

describe('새 학년도 4회차: 끝나지 않은 기록', () => {
  const B = { kind: 'roster' as const, driveId: 'd', id: 'old', name: '명단(앞).xlsx', webUrl: 'u', target: { driveId: 'd', id: 'f', name: '대진고 학생 통합 자료.xlsx', webUrl: 'u' } };
  const SB = { ...B, kind: 'schedule' as const, id: 'olds', name: '시간표(앞).xlsx', target: { driveId: 'd', id: 's', name: '시간표.xlsx', webUrl: 'u' } };
  const rec = (x: Partial<INyHistory>): INyHistory => ({ at: '2027-03-01T09:00:00Z', by: '나', year: 2027, parts: [], status: 'running', backups: [{ ...B }], ...x });
  const now = Date.parse('2027-03-01T12:00:00Z');

  it('이어받은 실행이 쓰기 전에 멈추면 앞 보관본으로 되돌리기·다시 하기가 그대로 남는다(R4A-1)', async () => {
    const f = fake(sheetHr2(), { files: { old: new ArrayBuffer(3) } });
    const save = async (): Promise<void> => {
      throw new Error('설정 저장 실패');
    };
    const r = await run(f, planHr(ROWS2, 2), { carry: rec({ backups: [{ ...B }, { ...SB }] }), save });
    expect(r.ok).toBe(false);
    expect(f.calls.some((c) => /^(PATCH|REPLACE)/.test(c))).toBe(false);
    expect(rollbackTarget([r.history!])).toBe(r.history);
    expect(carryFrom([r.history!])).toBe(r.history);
    expect(r.history!.backups.map((b) => b.id)).toEqual(['old', 'olds']);
  });

  it('이어받은 파일 가운데 이번에 되돌리지 않은 것이 있으면 끝나지 않은 기록으로 남고, 모두 되돌렸으면 바뀐 것 없음이다(R4A-1)', async () => {
    const files = (): { [id: string]: ArrayBuffer } => ({ old: new ArrayBuffer(3) });
    // 학생 통합 자료만 다시 올려 쓰다 실패·복구: 선생님 통합 자료는 앞 바꾸기에서 반쯤 바뀐 채
    const half = await run(fake(sheetHr2(), { files: files() }), planHr(ROWS2, 9), { carry: rec({ backups: [{ ...B }, { ...SB }] }) });
    expect([half.ok, half.restored]).toEqual([false, true]);
    expect(rollbackTarget([half.history!])!.backups.map((b) => b.id)).toEqual(['old', 'olds']);
    const all = await run(fake(sheetHr2(), { files: files() }), planHr(ROWS2, 9), { carry: rec({}) });
    expect([all.ok, all.restored]).toEqual([false, true]);
    expect(rollbackTarget([all.history!])).toBeUndefined();
  });

  it('실패했는데 자동 복구를 못 한 기록도 이어받는다', () => {
    const h = rec({ status: 'failed', restored: false });
    expect(carryFrom([h], now)).toBe(h);
  });

  it('하루가 넘은 끝나지 않은 기록은 이어받지 않고 먼저 되돌리게 한다', () => {
    const later = Date.parse('2027-03-03T12:00:00Z');
    expect(carryFrom([rec({})], later)).toBeUndefined();
    expect(staleUnfinished([rec({})], later)).toBeDefined();
    expect(staleUnfinished([rec({ rolledBackAt: 'x' })], later)).toBeUndefined();
    expect(staleUnfinished([rec({ status: 'done' })], later)).toBeUndefined();
  });

  it('명단·시간표가 모두 바뀐 채 끊긴 뒤 명단만 다시 하면, 시간표 보관본도 새 기록에 남긴다', async () => {
    const f = fake(sheetHr2(), { files: { old: new ArrayBuffer(3) } });
    const r = await run(f, planHr(ROWS2, 2), { carry: rec({ backups: [{ ...B }, { ...SB }] }) });
    expect(r.ok).toBe(true);
    expect(r.history!.carriedAt).toBe('2027-03-01T09:00:00Z');
    expect(r.history!.backups.map((b) => b.id).sort()).toEqual(['old', 'olds']);
    expect(rollbackTarget([r.history!])).toBe(r.history);
  });
});

describe('통합 자료 두 파일: 시트마다 맞는 파일에 쓴다', () => {
  const noWrites = (calls: string[]): boolean => !calls.some((c) => /^(PATCH|REPLACE)/.test(c) || /\/clear/.test(c));
  const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
  const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
  const sheets = (): Sheets => ({
    '담당 수업': { r0: 1, c0: 0, rows: [['학년도', '2026'], ['학기', '2'], [''], CH, ['2', 'A', '1', '국어', '국', '김가', '', '', '', 'A1', '국어', '국어']] },
    수강: { r0: 1, c0: 0, rows: [EH, ['2026', '2', '2학년', '1', '1', '가', '', '국어(3)', 'A1']] }
  });
  const coursePlan = (): INyPlan => ({
    year: 2027,
    // 이동반이 아직 정해지지 않은 줄(개설강의실 빈칸)도 그대로 쓴다
    roster: { ref: REF, sheets: [{ kind: 'enroll', sheet: '수강', header: EH, rows: [['2027', '1', '2학년', '1', '1', '나', '', '수학(3)', '']] }], expect: {} },
    schedule: {
      ref: SREF,
      sheets: [
        {
          kind: 'course',
          sheet: '담당 수업',
          header: CH,
          rows: [['2', 'B', '', '수학', '수', '이나', '', '', '', '', '수학', '수학']],
          labels: [
            { label: '학년도', value: '2027' },
            { label: '학기', value: '1' }
          ]
        }
      ],
      expect: {}
    }
  });

  it('담당 수업은 선생님 통합 자료에, 수강은 학생 통합 자료에 쓰고 두 파일 모두 보관본을 만든다', async () => {
    const f = fake(sheets());
    const r = await run(f, coursePlan());
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    const writes = f.calls.filter((c) => c.indexOf('PATCH') === 0);
    expect(writes.some((c) => c.indexOf('/items/s/workbook/worksheets/담당 수업/') >= 0)).toBe(true);
    expect(writes.some((c) => c.indexOf('/items/f/workbook/worksheets/수강/') >= 0)).toBe(true);
    expect(writes.some((c) => c.indexOf('/items/f/workbook/worksheets/담당 수업/') >= 0)).toBe(false);
    expect(writes.some((c) => c.indexOf('/items/s/workbook/worksheets/수강/') >= 0)).toBe(false);
    expect(f.calls.filter((c) => c.indexOf('BACKUP') === 0).length).toBe(2);
    expect(r.history!.backups.map((b) => b.kind).sort()).toEqual(['roster', 'schedule']);
    expect(r.history!.parts).toEqual(['수업(담당 수업)', '수업(수강)']);
    expect(String(f.cells['담당 수업']['1,1'].v)).toBe('2027');
    expect(f.calls.some((c) => c === 'REPLACE s')).toBe(false);
  });

  it('담당 수업 시트를 학생 통합 자료 쪽 계획에 넣으면 아무것도 바꾸지 않는다', async () => {
    const f = fake(sheets());
    const p = coursePlan();
    p.roster!.sheets.push(p.schedule!.sheets![0]);
    delete p.schedule;
    const r = await run(f, p);
    expect(r.ok).toBe(false);
    expect(r.error).toContain('선생님 통합 자료에 있어야');
    expect(noWrites(f.calls)).toBe(true);
  });

  it('routeSheets는 SHEET_FILE대로 나눈다', () => {
    const sp = (kind: NySheetKind): INySheetPlan => ({ kind, sheet: kind, header: [], rows: [] });
    const r = routeSheets([sp('homeroom'), sp('course'), sp('student'), sp('enroll')]);
    expect(r.roster.map((s) => s.kind)).toEqual(['homeroom', 'student', 'enroll']);
    expect(r.schedule.map((s) => s.kind)).toEqual(['course']);
  });

  it('시간표를 올리면 격자 시트만 바뀌고 선생님·담당 수업·시정표 시트는 남는다', async () => {
    const f = fake({}, { files: { s: await teacherBook() } });
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf: await scheduleBook(['김가', '이나'], ['1-1', '1-2']), expect: { teachers: 2, classes: 2 } } });
    expect(r.error).toBeUndefined();
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(f.files.s);
    expect(wb.worksheets.map((w) => w.name)).toEqual(['작성 방법', '선생님', '담당 수업', '교사 시간표', '학급 시간표', '시정표']);
    expect(String(wb.getWorksheet('교사 시간표')!.getCell('A3').value)).toBe('김가');
    expect(String(wb.getWorksheet('담당 수업')!.getCell('B1').value)).toBe('2026');
    expect(r.done.join(' ')).toContain('다른 시트 4개는 그대로');
  });

  it('미리 본 뒤 선생님 통합 자료가 바뀌었으면 시간표를 넣지 않는다', async () => {
    const f = fake({}, { files: { s: await teacherBook() } });
    const r = await run(f, { year: 2027, schedule: { ref: { ...SREF, eTag: '0' }, buf: await scheduleBook(['김가'], ['1-1']), expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('선생님 통합 자료가 바뀌었습니다');
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
  });
});

describe('새 학년도 바꾸기: 한 가지만 다시 올리기(리뷰 W1·W2·W5)', () => {
  /** 학급 격자만 있는 시간표 파일 */
  async function classOnlyBook(classes: string[]): Promise<ArrayBuffer> {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const c = wb.addWorksheet('학급');
    c.addRow(['학급', '월']);
    c.addRow(['', '1교시']);
    classes.forEach((n) => c.addRow([n, '국어']));
    return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  }

  it('학급 시간표만 올리면 학급만 바꾸고 교사 시간표는 그대로 두며, 교사 수는 세지 않는다', async () => {
    const buf = await classOnlyBook(['1-1', '1-2']);
    const f = fake({}, { files: { s: await teacherBook() } });
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf, expect: { teachers: 0, classes: 2 } } });
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    expect(r.done.join(' ')).toContain('교사 시간표는 올린 파일에 없어 지금 것 그대로');
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(f.files.s);
    expect(wb.getWorksheet('교사 시간표')!.getRow(3).getCell(1).value).toBe('옛선생');
    expect(wb.getWorksheet('학급 시간표')!.getRow(4).getCell(1).value).toBe('1-2');
  });

  it('시간표를 확인한 판(eTag)일 때만 쓰고, 그사이 바뀌었으면(412) 바뀌었다고 멈춘다', async () => {
    const buf = await scheduleBook(['김가'], ['1-1']);
    const f = fake({}, { files: { s: await teacherBook() }, replaceETag: '다른 판' });
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf, expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('선생님 통합 자료가 바뀌었습니다');
    expect(f.calls.filter((c) => c === 'REPLACE s').length).toBe(1);
  });

  const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
  const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
  const SH = ['학번', '학년', '반', '번호', '이름', '계정', '동아리'];
  const both = (): Sheets => ({
    '담당 수업': { r0: 1, c0: 0, rows: [['학년도', '2027'], ['학기', '1'], [''], CH, ['2', 'A', '1', '국어', '국', '김가', '', '', '', 'A1', '국어', '국어']] },
    수강: { r0: 1, c0: 0, rows: [EH, ['2027', '1', '2학년', '1', '1', '가', '', '국어(3)', 'A1'], ['2027', '1', '2학년', '1', '2', '나', '', '수학(3)', 'B1']] },
    학생: { r0: 1, c0: 0, rows: [SH, ['20101', '2', '1', '1', '가', '', ''], ['20102', '2', '1', '2', '나', '', '']] }
  });
  const courseOnly = (expectCourses: number): INyPlan => ({
    year: 2027,
    expectCourses,
    schedule: {
      ref: SREF,
      sheets: [
        {
          kind: 'course',
          sheet: '담당 수업',
          header: CH,
          rows: [
            ['2', 'A', '1', '국어', '국', '김가', '', '', '', 'A1', '국어', '국어'],
            ['2', 'B', '1', '수학', '수', '이나', '', '', '', 'B1', '수학', '수학']
          ]
        }
      ],
      expect: {}
    }
  });

  it('담당 수업만 다시 올리면 지금 수강 시트와 함께 세어 확인하고 담당 수업만 쓴다', async () => {
    const f = fake(both());
    const r = await run(f, courseOnly(2));
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    const writes = f.calls.filter((c) => c.indexOf('PATCH') === 0);
    expect(writes.some((c) => c.indexOf('/items/s/workbook/worksheets/담당 수업/') >= 0)).toBe(true);
    expect(writes.some((c) => c.indexOf('/items/f/') >= 0)).toBe(false);
    expect(r.history!.counts!.courses).toBe(2);
  });

  it('담당 수업만 다시 올렸는데 지금 수강과 함께 센 수업 수가 미리 본 것과 다르면 되돌린다', async () => {
    const f = fake(both());
    const r = await run(f, courseOnly(5));
    expect(r.ok).toBe(false);
    expect(r.error).toContain('수업이 5개여야 하는데 2개');
  });
});

describe('새 학년도 바꾸기: 학생 시트 동아리 옮기기·채우기(리뷰 C2·C3)', () => {
  const SH = ['학번', '학년', '반', '번호', '이름', '계정', '동아리'];
  const now = currentSchoolYear();
  const next = now + 1;
  const memberPath = (y: number): string => `우리 반/${y}학년도/학생 동아리 편성.xlsx`;
  async function memberBook(rows: string[][]): Promise<ArrayBuffer> {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('학생 동아리');
    ws.addRow(['학번', '이름', '동아리명']);
    rows.forEach((r) => ws.addRow(r));
    return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  }
  async function memberRows(buf: ArrayBuffer): Promise<string[][]> {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const out: string[][] = [];
    wb.worksheets[0].eachRow((row, i) => {
      if (i > 1) out.push([1, 2, 3].map((c) => String(row.getCell(c).value)));
    });
    return out;
  }
  const oldSheet = (): Sheets => ({ 학생: { r0: 1, c0: 0, rows: [SH, ['10101', '1', '1', '1', '가', '', '미술부'], ['10102', '1', '1', '2', '나', '', '']] } });
  const plan = (rows: string[][] = [['20101', '2', '1', '1', '가', '', ''], ['20102', '2', '1', '2', '나', '', '']]): INyPlan => ({
    year: next,
    roster: { ref: REF, sheets: [{ kind: 'student', sheet: '학생', header: SH, rows }], expect: { students: rows.length } }
  });

  it('바꾸기 전에 지난 학생 시트 동아리를 앱 설정 폴더 지난 학년도 파일로 옮겨 둔다', async () => {
    const f = fake(oldSheet());
    const r = await run(f, plan());
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c === `UPLOAD 설정/${memberPath(now)}`)).toBe(true);
    expect(await memberRows(f.files[f.settings[memberPath(now)]])).toEqual([['10101', '가', '미술부']]);
    // 옮긴 뒤에 시트를 바꾼다
    const up = f.calls.findIndex((c) => c.indexOf('UPLOAD 설정/') === 0);
    const firstPatch = f.calls.findIndex((c) => c.indexOf('PATCH') === 0);
    expect(up).toBeLessThan(firstPatch);
    expect(r.done.join(' ')).toContain(`${now}학년도 동아리(1줄)`);
  });

  it('같은 내용이 이미 있으면 쓰지 않고, 다른 내용이 있으면 복사해 둔 뒤 덮어쓴다', async () => {
    const same = fake(oldSheet(), { settingsFiles: { [memberPath(now)]: await memberBook([['10101', '가', '미술부']]) } });
    expect((await run(same, plan())).error).toBeUndefined();
    expect(same.calls.some((c) => c.indexOf('UPLOAD 설정/') === 0 || c.indexOf('PUT') === 0)).toBe(false);

    const diff = fake(oldSheet(), { settingsFiles: { [memberPath(now)]: await memberBook([['10101', '가', '농구부']]) } });
    const r = await run(diff, plan());
    expect(r.error).toBeUndefined();
    const copy = diff.calls.find((c) => c.indexOf(`UPLOAD 설정/우리 반/${now}학년도/학생 동아리 편성(`) === 0);
    expect(copy).toBeDefined();
    expect(r.done.join(' ')).toContain('남겨 둠');
    expect(await memberRows(diff.files[diff.settings[memberPath(now)]])).toEqual([['10101', '가', '미술부']]);
  });

  it('옮겨 두지 못하면 시작하지 않는다(시트 그대로)', async () => {
    const f = fake(oldSheet(), { failClub: true });
    const r = await run(f, plan());
    expect(r.ok).toBe(false);
    expect(r.error).toContain('옮겨 두지 못해 시작하지 않았습니다');
    expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(false);
  });

  it('새 학생 시트 동아리 칸이 비었으면 앱에서 미리 넣어 둔 새 학년도 동아리(설정 파일·대기)로 채운다', async () => {
    const pend = Buffer.from(JSON.stringify({ members: [{ id: '20102', name: '나', club: '독서부' }] }), 'utf8');
    const f = fake(oldSheet(), {
      settingsFiles: {
        [memberPath(next)]: await memberBook([['20101', '가', '축구부']]),
        [`우리 반/${next}학년도/동아리 대기.json`]: pend.buffer.slice(pend.byteOffset, pend.byteOffset + pend.byteLength) as ArrayBuffer
      }
    });
    const r = await run(f, plan());
    expect(r.error).toBeUndefined();
    expect(f.cells['학생']['2,6'].v).toBe('축구부');
    expect(f.cells['학생']['3,6'].v).toBe('독서부');
    expect(r.done.join(' ')).toContain('학생 2명의 빈 동아리 칸');
  });

  it('바꾼 뒤에는 새 학년도 동아리 칸이 기준이니 그 학년도 설정 파일에 옮김 표시를 남긴다(검토 3회차 Z2)', async () => {
    const mark = `우리 반/${next}학년도/동아리 칸으로 옮김.json`;
    const f = fake(oldSheet(), { settingsFiles: { [memberPath(next)]: await memberBook([['20101', '가', '축구부']]) } });
    const r = await run(f, plan());
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c === `UPLOAD 설정/${mark}`)).toBe(true);
    expect(JSON.parse(Buffer.from(f.files[f.settings[mark]]).toString('utf8')).sig).toBeTruthy();
    // 설정 파일은 지우지 않는다
    expect(f.files[f.settings[memberPath(next)]]).toBeDefined();
    // 새 학년도 설정 파일이 없으면 표시도 없다
    const g = fake(oldSheet());
    expect((await run(g, plan())).error).toBeUndefined();
    expect(g.calls.some((c) => c.indexOf('동아리 칸으로 옮김') >= 0)).toBe(false);
  });

  it('새 학생 시트에 이미 적힌 동아리는 그대로 둔다', async () => {
    const f = fake(oldSheet(), { settingsFiles: { [memberPath(next)]: await memberBook([['20101', '가', '축구부']]) } });
    const r = await run(f, plan([['20101', '2', '1', '1', '가', '', '농구부']]));
    expect(r.error).toBeUndefined();
    expect(f.cells['학생']['2,6'].v).toBe('농구부');
  });
});

describe('새 학년도 바꾸기: 검토 2회차(Y1·Y2·Y15)', () => {
  const SH = ['학번', '학년', '반', '번호', '이름', '계정', '동아리'];
  const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
  const now = currentSchoolYear();
  const memberPath = (y: number): string => `우리 반/${y}학년도/학생 동아리 편성.xlsx`;
  const oldSheet = (): Sheets => ({ 학생: { r0: 1, c0: 0, rows: [SH, ['10101', '1', '1', '1', '가상학생01', '', '미술부'], ['10102', '1', '1', '2', '가상학생02', '', '']] } });
  const plan = (year: number, rows: string[][]): INyPlan => ({
    year,
    roster: { ref: REF, sheets: [{ kind: 'student', sheet: '학생', header: SH, rows }], expect: { students: rows.length } }
  });
  /** 지금 학생 통합 자료(수강 시트 학년도만 의미 있음) */
  async function rosterBook(year: number): Promise<ArrayBuffer> {
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('학생').addRow(SH);
    const e = wb.addWorksheet('수강');
    e.addRow(EH);
    e.addRow([year, 1, '1', '1반', 1, '가상학생01', '', '국어(3)', 'A1']);
    return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  }

  it('Y1: 바꾸기 기록이 없어도 지금 파일의 수강 학년도가 지난 학년도면 지난 동아리를 그 학년도로 옮겨 둔다(3월 뒤 첫 바꾸기)', async () => {
    const f = fake(oldSheet(), { files: { f: await rosterBook(now - 1) } });
    // 같은 학년도(now)로 바꾸지만 학생 시트는 지난 학년도 것
    const r = await run(f, plan(now, [['10101', '1', '1', '1', '가상학생01', '', ''], ['10102', '1', '1', '2', '가상학생02', '', '']]));
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c === `UPLOAD 설정/${memberPath(now - 1)}`)).toBe(true);
    expect(r.done.join(' ')).toContain(`${now - 1}학년도 동아리(1줄)`);
  });

  it('Y1: 지금 파일의 수강 학년도가 새 학년도와 같고 학생도 겹치면 옮기지 않는다(학기 중 다시 바꾸기)', async () => {
    const f = fake(oldSheet(), { files: { f: await rosterBook(now) } });
    const r = await run(f, plan(now, [['10101', '1', '1', '1', '가상학생01', '', '미술부'], ['10102', '1', '1', '2', '가상학생02', '', '']]));
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c.indexOf('UPLOAD 설정/') === 0)).toBe(false);
  });

  it('Y1: 같은 학년도로 보여도 지금 학생과 올린 학생이 거의 겹치지 않으면 지난 학년도로 보고 옮겨 둔다', async () => {
    const f = fake(oldSheet());
    const r = await run(f, plan(now, [['20101', '2', '1', '1', '가상학생01', '', ''], ['20102', '2', '1', '2', '가상학생02', '', '']]));
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c === `UPLOAD 설정/${memberPath(now - 1)}`)).toBe(true);
    expect(r.done.join(' ')).toContain('거의 겹치지 않아');
  });

  it('번호만 거의 다 바뀐 확정 명단은 같은 학년도로 본다(지난 학년도로 보고 동아리를 옮기지 않음)', async () => {
    const f = fake(oldSheet());
    const r = await run(f, plan(now, [['10105', '1', '1', '5', '가상학생01', '', '미술부'], ['10106', '1', '1', '6', '가상학생02', '', '']]));
    expect(r.error).toBeUndefined();
    expect(r.done.join(' ')).not.toContain('거의 겹치지 않아');
    expect(f.calls.some((c) => c === `UPLOAD 설정/${memberPath(now - 1)}`)).toBe(false);
  });

  it('Y1: 바꾸기 직전에 새로 읽은 설정의 기록으로 시트 학년도를 정한다', async () => {
    const f = fake(oldSheet());
    const hist: INyHistory = { at: 'x', by: '나', year: now + 1, parts: ['학생 명단'], backups: [], status: 'done' };
    const data = { ...DATA, settings: { newYear: { history: [hist] } } } as unknown as Pick<IAppData, 'rosterDriveId' | 'settings' | 'settingsLoc'>;
    const r = await applyPlan(f.graph, DEFAULT_CONFIG, data, plan(now + 1, [['10101', '1', '1', '1', '가상학생01', '', ''], ['10102', '1', '1', '2', '가상학생02', '', '']]), '나');
    expect(r.error).toBeUndefined();
    // 기록으로 이미 새 학년도 명단이니 옮기지 않는다
    expect(f.calls.some((c) => c.indexOf('UPLOAD 설정/') === 0)).toBe(false);
  });

  it('Y2: 시간표 PUT 응답을 잃고 다시 보내 412가 나도, 지금 내용이 넣으려던 내용과 같으면 성공으로 본다', async () => {
    const f = fake({}, { files: { s: await teacherBook() } });
    let n = 0;
    (f.graph as unknown as { replaceContent: (d: string, id: string, buf: ArrayBuffer, ifMatch?: string) => Promise<void> }).replaceContent = async (_d, id, buf) => {
      f.calls.push(`REPLACE ${id}`);
      n++;
      if (n === 1) {
        // 서버에는 들어갔는데 응답을 잃음
        f.files[id] = buf;
        throw status(503, '응답 없음');
      }
      throw status(412, '판 다름');
    };
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf: await scheduleBook(['김가'], ['1-1']), expect: { teachers: 1, classes: 1 } } });
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    expect(r.history!.parts).toEqual(['시간표']);
  });

  it('Y2: 412인데 지금 내용이 다르면 바뀌었다고 멈추고, 다른 사람 내용을 지우지 않게 되돌리지 않는다', async () => {
    const f = fake({}, { files: { s: await teacherBook() } });
    let n = 0;
    (f.graph as unknown as { replaceContent: (d: string, id: string, buf: ArrayBuffer) => Promise<void> }).replaceContent = async (_d, id) => {
      f.calls.push(`REPLACE ${id}`);
      n++;
      if (n === 1) throw status(503, '응답 없음');
      throw status(412, '판 다름');
    };
    const r = await run(f, { year: 2027, schedule: { ref: SREF, buf: await scheduleBook(['김가'], ['1-1']), expect: { teachers: 1, classes: 1 } } });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('선생님 통합 자료가 바뀌었습니다');
    expect(f.calls.filter((c) => c === 'REPLACE s').length).toBe(2);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('Y15: 학생 시트를 새 학년도로 바꾸고 새 학년도 동아리 목록이 없으면 지난 학년도 목록을 옮긴다(지우지 않음)', async () => {
    const listBook = await clubListBook([{ club: '미술부', teachers: [{ name: '가상선생01' }], place: '미술실' }]);
    const f = fake(oldSheet(), { settingsFiles: { [`우리 반/${now}학년도/동아리 목록.xlsx`]: listBook } });
    const r = await run(f, plan(now + 1, [['20101', '2', '1', '1', '가상학생01', '', ''], ['20102', '2', '1', '2', '가상학생02', '', '']]));
    expect(r.error).toBeUndefined();
    expect(f.calls.some((c) => c === `UPLOAD 설정/우리 반/${now + 1}학년도/동아리 목록.xlsx`)).toBe(true);
    expect(f.files[f.settings[`우리 반/${now}학년도/동아리 목록.xlsx`]]).toBe(listBook);
    expect(r.done.join(' ')).toContain('동아리 목록 1개를 그대로 옮겼습니다');
  });
});

// 검토 5회차 F4: 센스쿨 계정 일괄 저장도 되돌리기 기록을 남기고, 멈추면 그때 잰 판(eTag)으로만 되돌린다. 값은 모두 지어낸 것
describe('센스쿨 계정 일괄 저장: 기록·되돌리기', () => {
  const head = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
  const sheets = (): Sheets => ({
    학생: { r0: 1, c0: 0, rows: [head, ['10101', '1', '1', '1', '가', 'a@x.kr', '', '', ''], ['10102', '1', '1', '2', '나', 'b@x.kr', 'senb00', '', '']] }
  });
  const up = [
    { id: '10101', value: 'sena01', clear: false, row: 2 },
    { id: '10102', value: 'senb02', clear: false, row: 3 }
  ];
  beforeEach(() => setAppEnv('production'));

  it('쓰기 전에 바꾸는 중 기록을 남기고, 끝나면 되돌릴 수 있는 기록을 돌려준다', async () => {
    const f = fake(sheets(), { ids: true });
    const saved: INyHistory[] = [];
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, { by: 'me@x.kr', saveRunning: async (h) => {
        saved.push(h);
      }
    });
    expect(r.ok).toBe(true);
    expect(saved.length).toBe(1);
    expect(saved[0].status).toBe('running');
    expect(saved[0].parts).toEqual(['센스쿨 계정']);
    expect(saved[0].backups[0].kind).toBe('roster');
    // 기록을 남긴 다음에야 칸을 쓴다
    const firstPatch = f.calls.findIndex((c) => c.indexOf('PATCH') === 0);
    expect(firstPatch).toBeGreaterThan(f.calls.findIndex((c) => c.indexOf('BACKUP') === 0));
    expect(r.history!.status).toBe('done');
    expect(rollbackTarget([r.history!])).toBe(r.history);
    expect(f.cells['학생']['2,6'].v).toBe('sena01');
  });

  it('기록을 남기지 못하면 아무 칸도 쓰지 않는다', async () => {
    const f = fake(sheets(), { ids: true });
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, {
      saveRunning: async () => {
        throw status(423);
      }
    });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('바꾸지 않았습니다');
    expect(f.calls.some((c) => c.indexOf('PATCH') === 0)).toBe(false);
  });

  // 바뀌는 줄이 떨어져 있어(2줄, 4줄) PATCH가 두 번 나간다
  const sheets3 = (): Sheets => ({
    학생: {
      r0: 1,
      c0: 0,
      rows: [head, ['10101', '1', '1', '1', '가', 'a@x.kr', '', '', ''], ['10102', '1', '1', '2', '나', 'b@x.kr', 'senb02', '', ''], ['10103', '1', '1', '3', '다', 'c@x.kr', '', '', '']]
    }
  });
  const up3 = [
    { id: '10101', value: 'sena01', clear: false, row: 2 },
    { id: '10102', value: 'senb02', clear: false, row: 3 },
    { id: '10103', value: 'senc03', clear: false, row: 4 }
  ];

  it('G4·H4: 두 번째 쓰기에서 멈추면 앱이 쓴 칸만 처음 값으로 되돌리고 파일 전체는 덮지 않는다', async () => {
    const f = fake(sheets3(), { ids: true, failPatch: { at: 2, status: 400 } });
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up3, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(true);
    expect(r.error).toContain(r.backup!);
    expect(r.error).toContain('앱이 쓴 칸');
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
    expect(f.cells['학생']['2,6']).toBeUndefined();
    expect(f.cells['학생']['3,6'].v).toBe('senb02');
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('H4·H14: 되돌리기 전에 앱이 쓴 칸을 다른 분이 고쳤으면 아무것도 쓰지 않고 보관본 이름을 알린다', async () => {
    const f = fake(sheets3(), { ids: true, failPatch: { at: 2, status: 400 } });
    const g = f.graph as unknown as { call: (m: string, u: string, b?: unknown) => Promise<unknown> };
    const call = g.call.bind(g);
    let patched = 0;
    g.call = async (m, u, b) => {
      const out = await call(m, u, b);
      if (m === 'PATCH' && ++patched === 1) f.cells['학생']['2,6'] = { v: '다른값' };
      return out;
    };
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up3, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(false);
    expect(r.error).toContain('일부 학생 칸이 바뀌었을 수 있습니다. 그사이 다른 분이 고친 칸이 있어 앱이 되돌리지 않았습니다.');
    expect(r.error).toContain(`보관 폴더의 '${r.backup}'`);
    expect(r.error).not.toContain('파일 판');
    expect(f.cells['학생']['2,6'].v).toBe('다른값');
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
    // 자동 복구를 못 했으니 '바꾸기 전으로 되돌리기' 대상으로 남는다
    expect(rollbackTarget([r.history!])).toBe(r.history);
  });

  it('G4: 첫 쓰기가 실패하면 쓴 것이 없어 되돌리지 않고 끝나지 않은 바꾸기도 남기지 않는다', async () => {
    const f = fake(sheets3(), { ids: true, failPatch: { at: 1, status: 400 } });
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up3, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(true);
    expect(r.error).toContain('바뀐 칸 없음');
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
    expect(r.history!.parts).toEqual([]);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('H2: 쓰기가 504로 끝났어도 서버에 쓰였으면 바뀐 칸 없음이라 하지 않고 칸을 처음 값으로 되돌린다', async () => {
    const f = fake(sheets(), { ids: true });
    const g = f.graph as unknown as { call: (m: string, u: string, b?: { values?: string[][] }) => Promise<unknown> };
    const call = g.call.bind(g);
    g.call = async (m, u, b) => {
      const out = await call(m, u, b);
      // 올린 값 쓰기는 서버에 들어간 뒤 응답을 잃는다(되돌리는 쓰기는 그대로)
      if (m === 'PATCH' && b && b.values && b.values.some((x) => /^sen[ab]0[12]$/.test(String(x[0])))) throw status(504, '응답 없음');
      return out;
    };
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.error).not.toContain('바뀐 칸 없음');
    expect(r.restored).toBe(true);
    expect(f.cells['학생']['2,6']).toBeUndefined();
    expect(f.cells['학생']['3,6'].v).toBe('senb00');
    expect(r.history!.parts).toEqual(['센스쿨 계정']);
    expect(r.history!.status).toBe('failed');
  });

  it('H2: 쓰기가 504로 끝나고 서버에도 쓰이지 않았으면 칸을 읽어 확인한 뒤 바뀐 칸 없음으로 끝낸다', async () => {
    const f = fake(sheets(), { ids: true });
    const g = f.graph as unknown as { call: (m: string, u: string, b?: unknown) => Promise<unknown> };
    const call = g.call.bind(g);
    g.call = async (m, u, b) => {
      if (m === 'PATCH') throw status(504, '응답 없음');
      return call(m, u, b);
    };
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.error).toContain('바뀐 칸 없음');
    expect(r.history!.parts).toEqual([]);
  });

  it('G4: 다시 읽은 센스쿨 칸이 앱이 쓴 값이 아니면(다른 분이 고침) 되돌리지 않는다', async () => {
    const f = fake(sheets(), { ids: true, corrupt: { sheet: '학생', key: '2,6', v: 'zz' } });
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(false);
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
    expect(f.calls.filter((c) => c.indexOf('PATCH') === 0).length).toBe(1);
    expect(r.error).toContain(r.backup!);
    expect(rollbackTarget([r.history!])).toBe(r.history);
  });

  it('H4: 쓰는 사이 다른 칸(이름)이 바뀌었어도 앱이 쓴 칸만 되돌려 그 칸은 그대로 남는다', async () => {
    const f = fake(sheets3(), { ids: true, failPatch: { at: 2, status: 400 } });
    const g = f.graph as unknown as { call: (m: string, u: string, b?: unknown) => Promise<unknown> };
    const call = g.call.bind(g);
    let patched = 0;
    g.call = async (m, u, b) => {
      const out = await call(m, u, b);
      if (m === 'PATCH' && ++patched === 1) f.cells['학생']['3,4'] = { v: '나바뀜' };
      return out;
    };
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up3, undefined, { saveRunning: async () => undefined });
    expect(r.restored).toBe(true);
    expect(f.cells['학생']['3,4'].v).toBe('나바뀜');
    expect(f.cells['학생']['2,6']).toBeUndefined();
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
  });

  it('G4: 쓰기가 칸에 남지 않았으면(칸이 처음 값) 바뀐 것이 없다고 본다', async () => {
    const f = fake(sheets3(), { ids: true, failPatch: { at: 2, status: 400 } });
    const g = f.graph as unknown as { call: (m: string, u: string, b?: unknown) => Promise<unknown> };
    const call = g.call.bind(g);
    g.call = async (m, u, b) => {
      const out = await call(m, u, b);
      if (m === 'PATCH') delete f.cells['학생']['2,6'];
      return out;
    };
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up3, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.restored).toBe(true);
    expect(r.error).toContain('바뀐 칸 없음');
    expect(f.calls.some((c) => c.indexOf('REPLACE') === 0)).toBe(false);
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  /**
   * 엑셀 서버가 쓰기 직후 한동안 옛 값을 돌려주는 상황(2026-12-24 신고): 쓰기(PATCH) 뒤 late번의 시트 읽기는 그 쓰기 전 내용을 돌려준다.
   * session이면 엑셀 세션 안의 읽기는 늘 지금 내용
   */
  const lateReads = (f: ReturnType<typeof fake>, late: number, session = false): { inSession: () => boolean } => {
    const g = f.graph as unknown as { call: (m: string, u: string, b?: unknown) => Promise<unknown>; withWorkbookSession?: unknown };
    const call = g.call.bind(g);
    let open = 0;
    let used = false;
    let left = 0;
    let old: unknown;
    if (session)
      g.withWorkbookSession = async (_d: string, _i: string, fn: () => Promise<unknown>): Promise<unknown> => {
        open++;
        used = true;
        try {
          return await fn();
        } finally {
          open--;
        }
      };
    g.call = async (m, u, b) => {
      if (m === 'PATCH') {
        const before = await call('GET', `${u.split('/range(')[0]}/usedRange(valuesOnly=true)`);
        const out = await call(m, u, b);
        old = before;
        left = late;
        return out;
      }
      if (/usedRange/.test(u) && !open && left > 0) {
        left--;
        return old;
      }
      return call(m, u, b);
    };
    return { inSession: () => used };
  };

  it('쓴 직후 옛 값이 읽혀도 잠시 뒤 다시 읽어 맞으면 성공으로 끝낸다', async () => {
    const f = fake(sheets(), { ids: true });
    lateReads(f, 2);
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, { saveRunning: async () => undefined });
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    expect(f.cells['학생']['2,6'].v).toBe('sena01');
    expect(f.cells['학생']['3,6'].v).toBe('senb02');
    expect(f.calls.filter((c) => c.indexOf('PATCH') === 0).length).toBe(1);
  });

  it('쓰기와 다시 읽어 확인하기를 한 엑셀 세션 안에서 한다(세션 밖에서는 옛 값만 읽혀도 성공)', async () => {
    const f = fake(sheets(), { ids: true });
    const s = lateReads(f, 1000, true);
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up, undefined, { saveRunning: async () => undefined });
    expect(r.error).toBeUndefined();
    expect(r.ok).toBe(true);
    expect(s.inSession()).toBe(true);
    expect(f.cells['학생']['2,6'].v).toBe('sena01');
  });

  it('쓰다 멈춘 뒤 옛 값이 읽혀도 바뀐 칸 없음이라 하지 않고, 쓴 칸을 처음 값으로 되돌린다', async () => {
    const f = fake(sheets3(), { ids: true, failPatch: { at: 2, status: 400 } });
    lateReads(f, 2);
    const r = await applySenColumn(f.graph, DEFAULT_CONFIG, DATA, 2027, up3, undefined, { saveRunning: async () => undefined });
    expect(r.ok).toBe(false);
    expect(r.error).not.toContain('바뀐 칸 없음');
    expect(r.error).toContain('처음 값으로 되돌렸습니다');
    expect(r.restored).toBe(true);
    expect(f.cells['학생']['2,6']).toBeUndefined();
    expect(rollbackTarget([r.history!])).toBeUndefined();
  });

  it('H4: restoreSen은 줄이 밀렸거나 다른 값이면 쓰지 않고, 앱이 쓴 값만 처음 값으로 쓴다', async () => {
    const H = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정'];
    const rows: string[][] = [H, ['10101', '1', '1', '1', '가', 'a@x.kr', 'new1'], ['10102', '1', '1', '2', '나', 'b@x.kr', 'old2']];
    const wrote: { row: number; text: string }[][] = [];
    const io = {
      read: async () => rows.map((r) => r.slice()),
      write: async (cells: { row: number; text: string }[]) => {
        wrote.push(cells);
        cells.forEach((c) => (rows[c.row - 1][6] = c.text));
      },
      header: 0,
      senCol: 6
    };
    const cells = [
      { row: 2, id: '10101', before: 'old1', after: 'new1' },
      { row: 3, id: '10102', before: 'old2', after: 'new2', maybe: true }
    ];
    // 줄이 밀림(2번 줄 학번이 다름)
    rows[1][0] = '10199';
    const moved = await restoreSen(io, cells, '보관본.xlsx');
    expect(moved.ok).toBe(false);
    expect(moved.conflict).toBe(true);
    expect(moved.why).toContain("보관 폴더의 '보관본.xlsx'");
    expect(wrote).toEqual([]);
    rows[1][0] = '10101';
    const yes = await restoreSen(io, cells, '보관본.xlsx');
    expect(yes.ok).toBe(true);
    expect(wrote).toEqual([[{ row: 2, text: 'old1' }]]);
    expect(rows[1][6]).toBe('old1');
    const again = await restoreSen(io, cells, '보관본.xlsx');
    expect(again.untouched).toBe(true);
  });
});
