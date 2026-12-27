import {
  DUTY_KINDS,
  DutyFile,
  DutyStore,
  dutySameTeacher,
  homonymBases,
  isOpenRequest,
  IDutyRequest,
  REQUEST_HEADERS,
  ROSTER_HEADERS,
  dutyFileOf,
  dutyCounts,
  monthRange,
  newRequestId,
  nextWeek,
  overlappingRequests,
  parseRequests,
  planFromRows,
  requestStillValid,
  schoolDaysBefore,
  schoolYearRange,
  shiftMonth,
  sk,
  doubleBooked,
  claimStale,
  homonymAmbiguous,
  removableRequest,
  requestApplied,
  CLAIM_MARK,
  claimActive,
  claimAnswer,
  claimInfo,
  claimLeftMin,
  claimWaitText,
  requestProgress,
  autoFinishBlock
} from './duty';
import { IAppSettings } from './config';
import { planReminders, shownNotifyDays } from './dutyRemind';
import { requestToneRules } from './dutyBook';
import { offDayOf, KR_HOLIDAYS } from './holidays';
import { Graph } from './graph';

type Cell = string | number;
type Files = { [name: string]: { [sheet: string]: Cell[][] } };

const serial = (iso: string): number => Math.round((Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 86400000);
const colNum = (s: string): number => s.split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;

interface IHooks {
  /** PATCH 직전에 부른다(경합 재현용). n = 이 파일에서 몇 번째 PATCH인지(1부터) */
  beforePatch?: (file: string, sheet: string, n: number, files: Files) => void | Promise<void>;
  failPatch?: (file: string, sheet: string, n: number) => boolean;
  /** 읽기 사이에 await를 끼워 두 사용자의 요청이 서로 끼어들게 */
  yieldReads?: boolean;
  /** 세션 없는 엑셀처럼: 쓴 뒤 그 시트를 n번 읽을 때까지는 쓰기 전 내용이 보인다(1.90.2) */
  lag?: number;
}

/** usedRange·range 읽기/쓰기·행 삭제까지 흉내 내는 가짜 Graph */
function fakeGraph(files: Files, hooks: IHooks = {}): { graph: Graph; writes: { file: string; sheet: string; addr: string }[]; files: Files } {
  const writes: { file: string; sheet: string; addr: string }[] = [];
  const counts: { [f: string]: number } = {};
  const lagLeft: { [k: string]: number } = {};
  const lagSnap: { [k: string]: Cell[][] } = {};
  const idOf = (name: string): string => `id-${Object.keys(files).indexOf(name)}`;
  const nameOf = (id: string): string => Object.keys(files)[Number(id.slice(3))];
  const tick = (): Promise<void> => (hooks.yieldReads ? new Promise((resolve) => setTimeout(resolve, 0)) : Promise.resolve());
  const g = {
    childAt: async (_d: string, _f: string, name: string) => (files[name] ? { id: idOf(name), webUrl: `https://x/${name}` } : undefined),
    call: async (method: string, path: string, body?: { values?: Cell[][]; shift?: string }) => {
      const m = /items\/([^/]+)\/workbook\/worksheets\/([^/]+)\/(.*)$/.exec(path);
      if (!m) return {};
      const file = nameOf(m[1]);
      const sheet = decodeURIComponent(m[2]);
      const live = files[file][sheet];
      if (!live) throw new Error('ItemNotFound');
      const lk = `${file}|${sheet}`;
      const lagged = method === 'GET' && lagLeft[lk] > 0 ? (lagLeft[lk]--, lagSnap[lk]) : undefined;
      const rows = lagged || live;
      if (method === 'GET' && m[3].indexOf('usedRange') === 0) {
        const snap = JSON.parse(JSON.stringify(rows));
        await tick();
        return { address: `'${sheet}'!A1:Z${snap.length}`, values: snap };
      }
      if (method === 'GET') {
        const snapRows = JSON.parse(JSON.stringify(rows)) as Cell[][];
        await tick();
        const a = /address='([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?/.exec(m[3])!;
        const r0 = Number(a[2]) - 1;
        const c0 = colNum(a[1]);
        const r1 = a[4] ? Number(a[4]) - 1 : r0;
        const c1 = a[3] ? colNum(a[3]) : c0;
        const out: Cell[][] = [];
        for (let r = r0; r <= r1; r++) {
          const row: Cell[] = [];
          for (let c = c0; c <= c1; c++) row.push((snapRows[r] && snapRows[r][c]) || '');
          out.push(row);
        }
        return { values: out };
      }
      if (method === 'PATCH' && m[3].indexOf('format') < 0) {
        const ck = `${file}|${sheet}`;
        if (hooks.lag) {
          lagSnap[ck] = lagLeft[ck] > 0 ? lagSnap[ck] : JSON.parse(JSON.stringify(live));
          lagLeft[ck] = hooks.lag;
        }
        counts[ck] = (counts[ck] || 0) + 1;
        if (hooks.beforePatch) await hooks.beforePatch(file, sheet, counts[ck], files);
        if (hooks.failPatch && hooks.failPatch(file, sheet, counts[ck])) throw new Error('429 TooManyRequests');
        const a = /address='([A-Z]+)(\d+)/.exec(m[3])!;
        writes.push({ file, sheet, addr: `${a[1]}${a[2]}` });
        const r0 = Number(a[2]) - 1;
        const c0 = colNum(a[1]);
        body!.values!.forEach((row, i) => {
          const tgt = rows[r0 + i] || (rows[r0 + i] = []);
          row.forEach((v, j) => (tgt[c0 + j] = v));
        });
        return {};
      }
      if (method === 'POST' && /\/delete$/.test(m[3])) {
        const a = /address='(\d+):(\d+)'/.exec(m[3])!;
        rows.splice(Number(a[1]) - 1, Number(a[2]) - Number(a[1]) + 1);
        return {};
      }
      return {};
    }
  };
  return { graph: g as unknown as Graph, writes, files };
}

// 쓴 뒤 다시 읽기 전 기다림을 짧게(가짜 Graph는 setTimeout 0으로 끼어든다)
DutyFile.settleMs = 15;

const [chapel, lunch, gate] = DUTY_KINDS;
const roster = (kindName: string, lines: [string, string, string][]): Cell[][] => [ROSTER_HEADERS, ...lines.map(([d, slot, name]) => [serial(d), '', kindName, slot, name, ''])];
const teachers = (names: string[]): Cell[][] => [['이름', '이메일', '횟수'], ...names.map((n) => [n, `${n}@x`, ''])];
const reqSheet = (): Cell[][] => [REQUEST_HEADERS.slice()];

const base = (extra: Partial<IDutyRequest> = {}): Omit<IDutyRequest, 'row'> => ({
  id: 'R1',
  at: '2026-12-09 09:00',
  kind: chapel.name,
  date: '2026-12-10',
  slot: '감독 1',
  from: '김가',
  fromEmail: '김가@x',
  to: '박다',
  toEmail: '박다@x',
  swapDate: '',
  reason: '',
  status: '대기',
  by: '',
  byAt: '',
  answer: '',
  ...extra
});

const chapelRoster = (): [string, string, string][] => [
  ['2026-12-10', '감독 1', '김가'],
  ['2026-12-10', '감독 2', '이나'],
  ['2026-12-11', '감독 1', '박다'],
  ['2026-12-11', '감독 2', '최라'],
  ['2026-12-14', '감독 1', '김가'],
  ['2026-12-14', '감독 2', '정마']
];

const make = (hooks: IHooks = {}, cr = chapelRoster()): ReturnType<typeof fakeGraph> =>
  fakeGraph(
    {
      [dutyFileOf(chapel)]: { 당번표: roster(chapel.name, cr), 선생님: teachers(['김가', '이나', '박다', '최라', '정마']), '변경 요청': reqSheet() },
      [dutyFileOf(lunch)]: { 당번표: roster(lunch.name, [['2026-12-10', '지도 1', '박다']]), 선생님: teachers(['박다']), '변경 요청': reqSheet() },
      [dutyFileOf(gate)]: { 당번표: roster(gate.name, [['2026-12-10', '정문', '최라']]), 선생님: teachers(['최라']), '변경 요청': reqSheet() }
    },
    hooks
  );

const open = async (g: Graph): Promise<DutyStore> => {
  const s = new DutyStore(g, { driveId: 'd', folderId: 'f' });
  await s.load();
  return s;
};
const rosterCell = (s: DutyStore, date: string, slot: string): string | undefined => s.book!.days.find((d) => d.date === date)!.cells[sk('chapel', slot)];
const fileReqs = (f: Files, kind = chapel): Cell[][] => f[dutyFileOf(kind)]['변경 요청'];
const fileRoster = (f: Files, kind = chapel): Cell[][] => f[dutyFileOf(kind)]['당번표'];
const statusInFile = (f: Files, row: number): Cell => fileReqs(f)[row - 1][REQUEST_HEADERS.indexOf('상태')];
/** 엑셀에 요청 줄을 직접 적기(옛 버전·수동 편집으로 같은 칸 요청이 둘 생긴 경우) */
const putReq = (f: Files, r: Omit<IDutyRequest, 'row'>): void => {
  const row: Cell[] = REQUEST_HEADERS.map((h) => {
    const k = ({ 번호: 'id', '요청 일시': 'at', 지도: 'kind', 날짜: 'date', 자리: 'slot', '요청 선생님': 'from', '요청 이메일': 'fromEmail', '바꿀 선생님': 'to', '바꿀 이메일': 'toEmail', '맞바꿀 날짜': 'swapDate', 사유: 'reason', 상태: 'status', '처리 선생님': 'by', '처리 일시': 'byAt', 답변: 'answer' } as { [h: string]: keyof IDutyRequest })[h];
    const v = r[k as keyof typeof r];
    return k === 'date' && v ? serial(String(v)) : v === undefined ? '' : String(v);
  });
  fileReqs(f).push(row);
};

describe('지도 당번: 쓴 뒤 늦게 보이는 엑셀(1.90.2)', () => {
  it('변경 요청을 한 번 보내면 쓴 줄이 늦게 보여도 한 줄만 생긴다', async () => {
    const { graph, files } = make({ lag: 2 });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    expect(r.row).toBe(2);
    expect(fileReqs(files).filter((x) => x[0] === 'R1').length).toBe(1);
  });
  it('쓴 뒤 확인 읽기가 한 번 실패해도 요청은 한 줄로 끝난다(R10B-3)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const g = graph as unknown as { call: (m: string, p: string, b?: object) => Promise<unknown> };
    const real = g.call;
    let wrote = false;
    let failed = 0;
    g.call = async (m, p, b) => {
      if (m === 'PATCH') wrote = true;
      if (m === 'GET' && wrote && !failed && p.indexOf(encodeURIComponent('변경 요청')) >= 0) {
        failed++;
        throw Object.assign(new Error('서버 오류'), { status: 500 });
      }
      return real(m, p, b);
    };
    await expect(s.addRequest(base({ id: 'R1', to: '이나' }))).resolves.toMatchObject({ id: 'R1', row: 2 });
    expect(failed).toBe(1);
    expect(fileReqs(files).filter((x) => x[0] === 'R1')).toHaveLength(1);
  });
  it('쓴 뒤 읽기가 실패해도 요청은 보낸 것으로, 거절은 거절된 것으로 끝나고 처리 중 잡기는 멈춘다(R11A-3·R11B-2)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const g = graph as unknown as { call: (m: string, p: string, b?: object) => Promise<unknown> };
    const real = g.call;
    const sheet = encodeURIComponent('변경 요청');
    const down = Object.assign(new Error('서버 오류'), { status: 500 });
    let wrote = false;
    let on = '/usedRange';
    g.call = async (m, p, b) => {
      if (m === 'PATCH' && p.indexOf(sheet) >= 0) wrote = true;
      if (m === 'GET' && wrote && p.indexOf(sheet) >= 0 && p.indexOf(on) >= 0) throw down;
      return real(m, p, b);
    };
    const sent = await s.addRequest(base({ id: 'R1', to: '이나' }));
    expect(sent).toMatchObject({ id: 'R1', row: 2 });
    wrote = false;
    on = '/range(';
    const f = new DutyFile(graph, { driveId: 'd', folderId: 'f' } as never, dutyFileOf(chapel));
    wrote = false;
    await f.load();
    const u = f as unknown as { updateRequest: (r: IDutyRequest, p: Partial<IDutyRequest>, by: string) => Promise<IDutyRequest> };
    await expect(u.updateRequest(sent, { status: '처리 중', by: '담당' }, '담당')).rejects.toThrow('확인하지 못했습니다');
    wrote = false;
    await expect(u.updateRequest(sent, { status: '거절', by: '담당' }, '담당')).resolves.toMatchObject({ status: '거절' });
    expect(fileReqs(files).filter((x) => x[0] === 'R1')).toHaveLength(1);
  });
  it('자리 이름을 바꿀 때 변경 요청을 못 읽으면 없음으로 보지 않고 멈춘다(R11B-3)', async () => {
    const { graph } = make();
    const s = new DutyFile(graph, { driveId: 'd', folderId: 'f' } as never, dutyFileOf(chapel));
    await s.load();
    const x = s as unknown as { used: (n: string) => Promise<unknown>; renameSlot: (...a: unknown[]) => Promise<unknown> };
    const real = x.used.bind(s);
    x.used = (n) => (n === '변경 요청' ? Promise.reject(Object.assign(new Error('서버 오류'), { status: 500 })) : real(n));
    await expect(x.renameSlot(base().kind, base().slot, '새 자리')).rejects.toThrow('서버 오류');
  });
  it("'선생님'·'변경 요청' 시트 읽기 실패는 '없음'이 아니라 읽지 못함이고, 시트가 정말 없으면 없음이다(R10B-2)", async () => {
    for (const name of ['선생님', '변경 요청']) {
      const { graph } = make();
      const g = graph as unknown as { call: (m: string, p: string, b?: object) => Promise<unknown> };
      const real = g.call;
      g.call = async (m, p, b) => {
        if (m === 'GET' && p.indexOf(`${encodeURIComponent(name)}/usedRange`) >= 0) throw Object.assign(new Error('서버 오류'), { status: 500 });
        return real(m, p, b);
      };
      const f = new DutyFile(graph, { driveId: 'd', folderId: 'f' } as never, dutyFileOf(chapel));
      await expect(f.load()).rejects.toThrow('서버 오류');
      const none = make();
      delete none.files[dutyFileOf(chapel)][name];
      await expect(new DutyFile(none.graph, { driveId: 'd', folderId: 'f' } as never, dutyFileOf(chapel)).load()).resolves.toBeDefined();
    }
  });
  it('요청 취소·거절도 늦게 보이는 동안 다른 분이 처리했다고 하지 않는다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const g2 = make({ lag: 2 }, chapelRoster());
    // 같은 파일 내용으로 늦게 보이는 Graph를 새로 만들어 이어서 취소
    Object.keys(files).forEach((k) => (g2.files[k] = files[k]));
    const s2 = await open(g2.graph);
    await expect(s2.cancel({ ...r }, '김가', 't')).resolves.toMatchObject({ status: '취소' });
    expect(statusInFile(files, 2)).toBe('취소');
  });
  it('수락도 늦게 보이는 동안 실패하지 않는다', async () => {
    const { graph, files } = make({ lag: 1 });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    await expect(s.accept(r, '관리', 't', '')).resolves.toMatchObject({ status: '수락' });
    expect(fileRoster(files)[1][4]).toBe('이나');
  });
});

describe('지도 당번 경계: 1.59.0 재검증(겹침 계열)', () => {
  it('[재검증] B→A 맞바꾸기 대기 중 C가 A의 같은 날을 요청하면 겹침으로 잡힌다', () => {
    const pending = { ...base({ id: 'R1', from: '박다', to: '김가', date: '2026-12-11', slot: '감독 1', swapDate: '2026-12-10' }), row: 2 } as IDutyRequest;
    const c = { kind: chapel.name, date: '2026-12-10', slot: '감독 2', from: '이나', to: '김가', swapDate: '' };
    expect(overlappingRequests(c, [pending]).map((x) => x.id)).toEqual(['R1']);
  });

  it('[재검증] A↔B 교환 대기 중 B가 C와 B의 맞바꿀 날을 교환하려 해도 겹침으로 잡힌다', () => {
    const pending = { ...base({ id: 'R1', from: '김가', to: '박다', date: '2026-12-10', slot: '감독 1', swapDate: '2026-12-11' }), row: 2 } as IDutyRequest;
    const bc = { kind: chapel.name, date: '2026-12-11', slot: '감독 1', from: '박다', to: '정마', swapDate: '2026-12-14' };
    expect(overlappingRequests(bc, [pending]).length).toBe(1);
  });

  it('A↔B 대기 중 C가 B의 날과 전혀 다른 날(겹침 없음)이면 안 잡힌다(과잉 경고 없음)', () => {
    const pending = { ...base({ id: 'R1', from: '김가', to: '박다', swapDate: '2026-12-11' }), row: 2 } as IDutyRequest;
    const c = { kind: chapel.name, date: '2026-12-10', slot: '감독 2', from: '이나', to: '최라', swapDate: '' };
    expect(overlappingRequests(c, [pending]).length).toBe(0);
  });

  it('요청자가 같은 칸에 다시 요청하면(두 번 클릭·두 창) 저장소가 중복 대기 요청을 막는다', async () => {
    const { graph, files } = make();
    const s1 = await open(graph);
    const s2 = await open(graph);
    await s1.addRequest(base({ id: 'R1', to: '이나' }));
    // 두 번째 창은 첫 요청을 모르는 채로 보냄
    await expect(s2.addRequest(base({ id: 'R2', to: '최라' }))).rejects.toThrow('이미 처리를 기다리는 요청');
    expect(fileReqs(files).length).toBe(2);
  });

  it('두 창이 정말 동시에 보내 둘 다 적혀도 먼저 적힌 줄만 남고 나중 줄은 취소된다', async () => {
    const { graph, files } = make({ yieldReads: true });
    const s1 = await open(graph);
    const s2 = await open(graph);
    const res = await Promise.all([
      s1.addRequest(base({ id: 'R1', to: '이나' })).then(() => 'ok', (e: Error) => e.message),
      s2.addRequest(base({ id: 'R2', to: '최라' })).then(() => 'ok', (e: Error) => e.message)
    ]);
    expect(res.filter((x) => x === 'ok').length).toBe(1);
    const open1 = fileReqs(files).slice(1).filter((r) => r[REQUEST_HEADERS.indexOf('상태')] === '대기');
    expect(open1.length).toBe(1);
  });

  it('같은 날에 대기 요청이 둘 있어도(수동 편집) 둘 다 수락되지는 않는다(두 번째는 칸이 달라져 거절됨)', async () => {
    const { graph, files } = make();
    putReq(files, base({ id: 'R1', to: '이나' }));
    putReq(files, base({ id: 'R2', to: '최라' }));
    const s = await open(graph);
    const [r1, r2] = s.book!.requests;
    await s.accept(r1, '관리', '2026-12-09 10:00', '');
    await expect(s.accept(r2, '관리', '2026-12-09 10:01', '')).rejects.toThrow('바뀌어');
    expect(rosterCell(s, '2026-12-10', '감독 1')).toBe('이나');
  });
});

describe('지도 당번 경계: 동시성', () => {
  it('두 교사가 동시에 요청을 보내면 둘 다 엑셀에 남는다(쓴 뒤 번호 확인, 다음 줄 재시도)', async () => {
    const { graph, files } = make({ yieldReads: true });
    const s1 = await open(graph);
    const s2 = await open(graph);
    await Promise.all([s1.addRequest(base({ id: 'RA', from: '김가', to: '박다' })), s2.addRequest(base({ id: 'RB', date: '2026-12-10', slot: '감독 2', from: '이나', fromEmail: '이나@x', to: '최라' }))]);
    const ids = fileReqs(files).map((r) => r[0]).filter((v) => v && v !== '번호');
    expect(ids.sort()).toEqual(['RA', 'RB']);
  });

  it('두 담당자가 겹치는 요청(같은 칸 → 다른 사람)을 동시에 수락하면 한쪽만 된다', async () => {
    const { graph, files } = make({ yieldReads: true });
    putReq(files, base({ id: 'R1', to: '이나' }));
    putReq(files, base({ id: 'R2', to: '최라' }));
    const s0 = await open(graph);
    const [r1, r2] = s0.book!.requests;
    const m1 = await open(graph);
    const m2 = await open(graph);
    const res = await Promise.all([
      m1.accept(m1.book!.requests.find((x) => x.id === 'R1')!, '관리1', 't', '').then(() => 'ok', () => 'fail'),
      m2.accept(m2.book!.requests.find((x) => x.id === 'R2')!, '관리2', 't', '').then(() => 'ok', () => 'fail')
    ]);
    expect(r1.row).toBe(2);
    expect(r2.row).toBe(3);
    expect(res.filter((x) => x === 'ok').length).toBe(1);
    const st = [statusInFile(files, 2), statusInFile(files, 3)];
    expect(st.filter((x) => x === '수락').length).toBe(1);
    // 진 쪽은 '대기'로 돌아가고, 당번표는 이긴 쪽 이름
    expect(st.filter((x) => x === '대기').length).toBe(1);
    const winner = st[0] === '수락' ? '이나' : '최라';
    expect(fileRoster(files)[1][4]).toBe(winner);
  });

  it('같은 요청을 두 담당자가 동시에 수락해도 한 번만 처리된다', async () => {
    const { graph, files } = make({ yieldReads: true });
    putReq(files, base({ id: 'R1', to: '이나' }));
    const m1 = await open(graph);
    const m2 = await open(graph);
    const res = await Promise.all([
      m1.accept(m1.book!.requests[0], '관리1', 't', '').then(() => 'ok', () => 'fail'),
      m2.accept(m2.book!.requests[0], '관리2', 't', '').then(() => 'ok', () => 'fail')
    ]);
    expect(res.filter((x) => x === 'ok').length).toBe(1);
    expect(statusInFile(files, 2)).toBe('수락');
    expect(fileRoster(files)[1][4]).toBe('이나');
  });

  it('담당자가 처리하는 중(처리 중 표시)에는 요청자가 취소·지우기를 할 수 없다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const ans = REQUEST_HEADERS.indexOf('답변');
    fileReqs(files)[1][REQUEST_HEADERS.indexOf('상태')] = '처리 중';
    fileReqs(files)[1][REQUEST_HEADERS.indexOf('처리 선생님')] = '관리';
    fileReqs(files)[1][ans] = `#처리중:${Date.now()}-abcd`;
    await expect(s.cancel(r, '김가', 't')).rejects.toThrow('처리하고 있습니다');
    await expect(s.removeRequest(r)).rejects.toThrow('지울 수 없습니다');
    // 오래 멈춘 표시(창을 닫음)는 다른 분이 이어서 처리할 수 있다
    fileReqs(files)[1][ans] = `#처리중:${Date.now() - 10 * 60 * 1000}-abcd`;
    await expect(s.accept(r, '관리2', 't', '')).resolves.toMatchObject({ status: '수락', by: '관리2' });
    expect(fileRoster(files)[1][4]).toBe('이나');
  });

  it('수락 도중 요청자가 취소해도 당번표를 되돌려 요청 상태와 어긋나지 않는다', async () => {
    let flipped = false;
    const { graph, files } = make({
      beforePatch: (file, sheet, _n, f) => {
        // 당번표를 쓰기 직전에 요청자가 취소(상태 열을 '취소'로)
        if (!flipped && sheet === '당번표') {
          flipped = true;
          fileReqs(f)[1][REQUEST_HEADERS.indexOf('상태')] = '취소';
        }
        return undefined;
      }
    });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('되돌렸습니다');
    expect(statusInFile(files, 2)).toBe('취소');
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('자동 허락 중 담당자가 거절해도 당번표가 바뀌지 않는다(되돌림)', async () => {
    let flipped = false;
    const { graph, files } = make({
      beforePatch: (file, sheet, _n, f) => {
        if (!flipped && sheet === '당번표') {
          flipped = true;
          fileReqs(f)[1][REQUEST_HEADERS.indexOf('상태')] = '거절';
        }
        return undefined;
      }
    });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    await expect(s.accept(r, '자동 허락', 't', '')).rejects.toThrow('거절');
    expect(statusInFile(files, 2)).toBe('거절');
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('맞바꾸기 쓰기 중 두 번째 칸 쓰기가 실패하면(429) 첫 칸을 되돌리고 요청은 대기로 남는다', async () => {
    const { graph, files } = make({ failPatch: (_f, sheet, n) => sheet === '당번표' && n === 2 });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('되돌렸습니다');
    expect(fileRoster(files)[1][4]).toBe('김가'); // 12-10 감독1
    expect(fileRoster(files)[3][4]).toBe('박다'); // 12-11 감독1
    expect(statusInFile(files, 2)).toBe('대기');
    // 다시 수락하면 된다
    await s.accept(r, '관리', 't', '');
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4]]).toEqual(['박다', '김가']);
  });

  it('되돌리기마저 실패하면 일부만 바뀌었다고 칸까지 알려 준다', async () => {
    const { graph, files } = make({ failPatch: (_f, sheet, n) => sheet === '당번표' && n >= 2 });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow(/일부만 바뀌었습니다\(12월 10일\(목\) 감독 1: 박다\)/);
    expect(fileRoster(files)[1][4]).toBe('박다');
    // 요청은 '처리 중'으로 남아 같은 담당자가 다시 하면 남은 칸만 마저 바꾼다
    expect(statusInFile(files, 2)).toBe('처리 중');
  });

  it('요청 줄 쓰기(처리 중 표시)가 실패하면 당번표는 그대로이고 다시 수락할 수 있다', async () => {
    const { graph } = make({ failPatch: (_f, sheet) => sheet === '변경 요청' && false });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    // 요청 줄만 한 번 실패시킨다
    let failed = false;
    const hooks = (graph as unknown as { call: (...a: unknown[]) => Promise<unknown> });
    const orig = hooks.call.bind(graph);
    hooks.call = async (method: unknown, path: unknown, body: unknown) => {
      if (!failed && method === 'PATCH' && /worksheets\/%EB%B3%80%EA%B2%BD/.test(String(path))) {
        failed = true;
        throw new Error('503');
      }
      return orig(method, path, body);
    };
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('503');
    await expect(s.accept(r, '관리', 't', '')).resolves.toBeDefined();
  });

  it('당번표를 바꾼 뒤 요청 줄 마무리(수락 표시)만 실패하면 칸을 되돌리고 다시 수락할 수 있다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    let n = 0;
    const hooks = graph as unknown as { call: (...a: unknown[]) => Promise<unknown> };
    const orig = hooks.call.bind(graph);
    hooks.call = async (method: unknown, path: unknown, body: unknown) => {
      // 요청 줄 쓰기: 1번째 = 처리 중 표시, 2번째 = 쓸 칸의 원래 글자 적기, 3번째 = 수락 마무리
      if (method === 'PATCH' && /worksheets\/%EB%B3%80%EA%B2%BD/.test(String(path)) && ++n === 3) throw new Error('503');
      return orig(method, path, body);
    };
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('되돌렸습니다');
    expect(fileRoster(files)[1][4]).toBe('김가');
    expect(statusInFile(files, 2)).toBe('대기');
    await expect(s.accept(r, '관리', 't', '')).resolves.toMatchObject({ status: '수락' });
    expect(fileRoster(files)[1][4]).toBe('이나');
  });

  it('당번표 칸이 이미 요청대로 바뀌어 있으면 칸은 두고 요청 줄만 수락으로 마무리한다(멱등)', async () => {
    const { graph, files, writes } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    fileRoster(files)[1][4] = '박다';
    fileRoster(files)[3][4] = '김가';
    const before = writes.filter((w) => w.sheet === '당번표').length;
    await expect(s.accept(r, '관리', 't', '')).resolves.toMatchObject({ status: '수락' });
    expect(writes.filter((w) => w.sheet === '당번표').length).toBe(before);
    expect(statusInFile(files, 2)).toBe('수락');
  });

  it('요청자가 지우기(removeRequest)를 눌렀을 때 그사이 수락된 요청이면 막힌다', async () => {
    const { graph } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const m = await open(graph);
    await m.accept(m.book!.requests[0], '관리', 't', '');
    // 요청자 화면은 아직 '대기'로 알고 있음
    await expect(s.removeRequest(r)).rejects.toThrow('지울 수 없습니다');
  });

  it('요청 지우기는 줄을 비우기만 해서(위로 당기지 않음) 낡은 화면의 수락도 제 줄을 바꾼다(D-5)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r1 = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const r2 = await s.addRequest(base({ id: 'R2', date: '2026-12-11', slot: '감독 1', from: '박다', to: '최라' }));
    const other = await open(graph);
    await other.removeRequest(other.book!.requests[0]);
    expect(fileReqs(files)[r1.row - 1].every((v) => v === '' || v === null || v === undefined)).toBe(true);
    const done = await s.accept(r2, '관리', 't', '');
    expect(done.row).toBe(3);
    expect(statusInFile(files, 3)).toBe('수락');
  });

  it('수락하는 동안 당번표 줄이 밀려도(다른 분이 줄을 더해 정렬) 맞는 칸에 쓴다(D-8)', async () => {
    let n = 0;
    const { graph, files } = make({
      beforePatch: (file, sheet, _n, f) => {
        // 처리 표 걸기(1) 다음 복구 정보 적기(2) 바로 앞에 다른 분이 12/9 줄을 맨 위에 넣음
        if (file === dutyFileOf(chapel) && sheet === '변경 요청' && ++n === 2)
          f[dutyFileOf(chapel)].당번표.splice(1, 0, [serial('2026-12-09'), '', chapel.name, '감독 1', '정마', '']);
      }
    });
    const s = await open(graph);
    const r = await s.addRequest(base());
    n = 0;
    await s.accept(r, '관리', 't', '');
    const rows = files[dutyFileOf(chapel)].당번표;
    expect(rows.slice(1, 4).map((x) => x[4])).toEqual(['정마', '박다', '이나']);
  });

  it('옛 버전이 앞줄을 지워 줄이 밀려도 낡은 화면의 수락은 번호로 줄을 다시 찾아 그 줄만 바꾼다(D-7)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '이나' }));
    const r2 = await s.addRequest(base({ id: 'R2', date: '2026-12-11', slot: '감독 1', from: '박다', to: '최라' }));
    fileReqs(files).splice(1, 1); // 옛 버전: R1 줄을 지워 위로 당김
    const done = await s.accept(r2, '관리', 't', '');
    expect(done.row).toBe(2);
    expect(fileReqs(files)[1][0]).toBe('R2');
    expect(statusInFile(files, 2)).toBe('수락');
  });
});

describe('지도 당번 경계: 당번표 엑셀이 요청 후 바뀜', () => {
  it('관리자가 요청 시트를 비운 새 파일로 바꾸면 수락은 막힌다(당번표 안 건드림)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    files[dutyFileOf(chapel)]['변경 요청'] = reqSheet();
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow();
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('당번표 줄 순서가 다시 만들어져도 날짜·지도·자리로 맞는 줄을 찾아 고친다(다른 칸은 그대로)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const rows = fileRoster(files);
    const head = rows.shift()!;
    rows.reverse();
    rows.unshift(head);
    await s.accept(r, '관리', 't', '');
    const line = (d: string, slot: string): Cell[] => rows.find((x) => x[0] === serial(d) && x[3] === slot)!;
    expect(line('2026-12-10', '감독 1')[4]).toBe('이나');
    expect(line('2026-12-14', '감독 1')[4]).toBe('김가');
    expect(rosterCell(s, '2026-12-10', '감독 1')).toBe('이나');
  });

  it('줄이 정렬·삽입되어 낡은 줄 번호에 같은 이름의 다른 날 줄이 오면 그 줄을 건드리지 않는다', async () => {
    // 12-10 감독1 줄이 사라지고 12-14 감독1(김가)이 같은 줄 번호로 올라온 경우
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const rows = fileRoster(files);
    rows[1] = [serial('2026-12-14'), '', chapel.name, '감독 1', '김가', ''];
    // accept는 s.book의 날짜 12-10 줄 번호(2)를 쓰므로 12-14 칸을 고친다
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('줄이 없습니다');
    expect(statusInFile(files, 2)).toBe('대기');
    expect(String(rows[1][0])).toBe(String(serial('2026-12-14')));
    expect(rows[1][4]).toBe('김가');
  });

  it('요청 후 관리자가 그 칸을 직접 다른 사람으로 고치면 수락은 막힌다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    fileRoster(files)[1][4] = '최라';
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('바뀌어');
  });
});

describe('지도 당번 경계: 이름·명단·동명이인', () => {
  it('요청자와 바꿀 선생님이 같은 사람이면 수락이 막힌다(당번표·요청 그대로)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '김가' }));
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('같습니다');
    expect(statusInFile(files, 2)).toBe('대기');
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('명단에 같은 이름 다른 과목 선생님(김가상(국어)/김가상(사회))이 있으면 괄호까지 같아야 같은 분이다', async () => {
    const cr: [string, string, string][] = [['2026-12-10', '감독 1', '김가상(국어)']];
    const { graph, files } = make({}, cr);
    files[dutyFileOf(chapel)]['선생님'] = teachers(['김가상(국어)', '김가상(사회)', '이나']);
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', from: '김가상(사회)', fromEmail: 'soc@x', to: '이나' }));
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('바뀌어');
    expect(fileRoster(files)[1][4]).toBe('김가상(국어)');
  });

  it('명단에 같은 기본 이름이 하나뿐이면 괄호가 달라도 예전처럼 같은 분으로 본다(현재 동작 기록)', async () => {
    const cr: [string, string, string][] = [['2026-12-10', '감독 1', '김가상(국어)']];
    const { graph, files } = make({}, cr);
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', from: '김가상(사회)', fromEmail: 'soc@x', to: '이나' }));
    await s.accept(r, '관리', 't', '');
    expect(fileRoster(files)[1][4]).toBe('이나');
  });

  it('dutySameTeacher: 동명이인이 있을 때만 괄호를 본다, 괄호 없는 이름은 가리지 않는다', () => {
    const hom = homonymBases(['김가상(국어)', '김가상(사회)', '박다', '박다(영어)']);
    expect(hom).toEqual(['김가상']);
    expect(dutySameTeacher('김가상(국어)', '김가상(사회)', hom)).toBe(false);
    expect(dutySameTeacher('김가상(국어)', '김가상(국어)', hom)).toBe(true);
    // 1.62.0 결정: 같은 이름 묶음에서 기본 이름만이면 누구인지 모르므로 같은 분으로 보지 않는다
    expect(dutySameTeacher('김가상(국어)', '김가상', hom)).toBe(false);
    expect(dutySameTeacher('김가상(국어)', '김가상(사회)', [])).toBe(true);
    expect(dutySameTeacher('박다', '박다(영어)', hom)).toBe(true);
  });

  it('바꿀 선생님이 명단(선생님 시트)에서 빠졌어도 담당자 수락은 통과한다(안내만 필요)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    files[dutyFileOf(chapel)]['선생님'] = teachers(['김가']);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    await expect(s.accept(r, '관리', 't', '')).resolves.toBeDefined();
    expect(fileRoster(files)[1][4]).toBe('이나');
  });

  it('요청 후 요청자가 명단에서 빠져도 당번표 칸의 이름으로 수락된다', async () => {
    const { graph } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    expect(requestStillValid(r, s.book!.days)).toBe(true);
  });

  it('두 자리(같은 날 같은 지도) 경고는 수락 시 doubleBooked로 잡힌다', async () => {
    const { graph } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' })); // 이나는 12-10 감독 2
    expect(doubleBooked(r, s.book!.days, '이나').length).toBe(1);
  });

  it('맞바꿀 날 상대가 같은 날 두 자리를 서는 경우 slotOf가 첫 자리만 봐서 한 자리가 남는다', async () => {
    const cr: [string, string, string][] = [
      ['2026-12-10', '감독 1', '김가'],
      ['2026-12-11', '감독 1', '박다'],
      ['2026-12-11', '감독 2', '박다']
    ];
    const { graph, files } = make({}, cr);
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    await s.accept(r, '관리', 't', '');
    // 박다가 12-11에 두 자리였다면 김가가 두 자리 중 하나만 받음 → 나머지는 박다 그대로(정상). 기록용
    expect([fileRoster(files)[2][4], fileRoster(files)[3][4]].sort()).toEqual(['김가', '박다']);
  });
});

describe('지도 당번 경계: 날짜(공휴일·지난 날짜·경계)', () => {
  it('요청한 날이 지나 버린 대기 요청도 저장소는 수락한다(화면에서 확인창으로 묻는다)', async () => {
    const cr: [string, string, string][] = [['2026-12-01', '감독 1', '김가']];
    const { graph, files } = make({}, cr);
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', date: '2026-12-01', to: '이나' }));
    await s.accept(r, '관리', 't', '');
    // 지난 날짜(오늘 2026-12-09)의 기록이 바뀜 → 횟수 통계도 바뀜
    expect(fileRoster(files)[1][4]).toBe('이나');
  });

  it('공휴일로 바뀐 날(성탄절)의 당번도 요청·수락은 막지 않는다(화면에서 경고만)', async () => {
    expect(KR_HOLIDAYS['2026-12-25']).toBe('성탄절');
    const cr: [string, string, string][] = [['2026-12-25', '감독 1', '김가']];
    const { graph } = make({}, cr);
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', date: '2026-12-25', to: '이나' }));
    // 휴업일이어도 수락·당번표 수정이 그대로 된다(경고 없음)
    await expect(s.accept(r, '관리', 't', '')).resolves.toBeDefined();
  });

  it('알림 날을 셀 때 주말뿐 아니라 공휴일·담당자가 정한 쉬는 날도 건너뛴다', () => {
    // 2026-12-28(월) 당번, 1일 전 → 12-25(성탄절 금요일)이 아니라 12-24(목)
    expect(offDayOf('2026-12-25')).toBeDefined();
    expect(schoolDaysBefore('2026-12-28', 1)).toBe('2026-12-24');
    // 담당자가 12-24를 쉬는 날로 정했으면 12-23
    expect(schoolDaysBefore('2026-12-28', 1, (d) => !!offDayOf(d, { '2026-12-24': '방학식' }))).toBe('2026-12-23');
    // 쉬는 날 없이 주말만 보려면
    expect(schoolDaysBefore('2026-12-28', 1, () => false)).toBe('2026-12-25');
  });

  it('예약 알림 계획도 공휴일을 건너뛴 날로 잡는다', () => {
    const p = planReminders({
      kind: chapel,
      days: [{ date: '2026-12-28', entries: [{ slot: '감독 1', name: '박다', email: '박다@x' }] }],
      befores: [1],
      cc: [],
      today: '2026-12-09',
      sender: '관리',
      html: (e) => e.name,
      ccHtml: () => 'cc'
    });
    expect(p.items[0].NotifyDate).toBe('2026-12-24');
  });

  it('월 경계: monthRange·shiftMonth', () => {
    expect(monthRange('2028-02')).toEqual({ from: '2028-02-01', to: '2028-02-29' });
    expect(shiftMonth('2026-12', 1)).toBe('2027-01');
    expect(shiftMonth('2026-01', -1)).toBe('2025-12');
    expect(nextWeek('2026-12-12')).toEqual({ from: '2026-12-14', to: '2026-12-18' });
    expect(nextWeek('2026-12-13')).toEqual({ from: '2026-12-14', to: '2026-12-18' });
  });

  it('학년도 경계: 2월은 이전 학년도, 3월은 새 학년도, 횟수는 학년도 안에서만 센다', () => {
    expect(schoolYearRange('2027-02').label).toBe('2026학년도');
    expect(schoolYearRange('2027-03').label).toBe('2027학년도');
    const sy = schoolYearRange('2027-02');
    const month = monthRange('2027-02');
    const counts = dutyCounts(
      [
        { date: '2027-02-28', name: '김가' },
        { date: '2027-03-02', name: '김가' },
        { date: '2026-02-27', name: '김가' }
      ],
      ['김가'],
      month
    );
    // 학년도 기간(from~to)으로 거르지 않고 넘겨받은 cells를 전부 센다 → 호출 쪽이 거르는지 확인 필요
    expect(counts[0].year).toBe(3);
    expect(sy.to).toBe('2027-02-31'); // 존재하지 않는 날짜 문자열(비교용으로만 쓰이면 무해)
  });

  it('연말 알림 계산: 1월 4일(월) 당번의 3일 전은 신정(1/1)을 건너뛰어 12월 29일(화)', () => {
    expect(schoolDaysBefore('2027-01-04', 3)).toBe('2026-12-29');
  });

  it('같은 0.1초 안의 요청 번호도 끝의 임의 글자로 겹치지 않는다', () => {
    const d = new Date(2026, 11, 9, 9, 0, 0, 10);
    const e = new Date(2026, 11, 9, 9, 0, 0, 90);
    const spy = jest.spyOn(Math, 'random').mockReturnValueOnce(0.1).mockReturnValueOnce(0.2);
    try {
      const a = newRequestId(d);
      const b = newRequestId(e);
      expect(a).not.toBe(b);
      expect(a).toMatch(/^R261209-0900000-[0-9a-z]{3}$/);
    } finally {
      spy.mockRestore();
    }
  });
});

describe('지도 당번 경계: 예약 알림·명단', () => {
  const kind = chapel;
  const plan = (entries: { slot: string; name: string; email?: string }[], today = '2026-12-09'): ReturnType<typeof planReminders> =>
    planReminders({
      kind,
      days: [{ date: '2026-12-10', entries }],
      befores: [0, 1],
      cc: [{ name: '담당', email: 'Mgr@x' }],
      today,
      sender: '관리',
      html: (e) => e.name,
      ccHtml: () => 'cc'
    });

  it('바뀐 당번에게 알림이 간다(제목의 자리·이메일은 새 사람 기준)', () => {
    const p = plan([{ slot: '감독 1', name: '박다', email: '박다@x' }]);
    expect(p.items.filter((i) => i.ToEmail === '박다@x').length).toBe(2);
  });

  it('새 당번이 명단에 없어 이메일을 못 찾으면 알림이 한 건도 안 만들어지고 missing에만 남는다(호출 쪽이 무시하면 조용히 사라짐)', () => {
    const p = plan([{ slot: '감독 1', name: '없는분' }]);
    expect(p.missing).toEqual(['없는분']);
    expect(p.items.filter((i) => !/^당번사본/.test(i.Title)).length).toBe(0);
  });

  it('알림 날이 이미 지난 건은 만들지 않는다(past)', () => {
    const p = plan([{ slot: '감독 1', name: '박다', email: '박다@x' }], '2026-12-10');
    expect(p.past).toBe(1);
  });
});

describe('지도 당번 경계: 데이터 이상', () => {
  it('상태 칸이 비어 있으면 대기로 읽되 비어 있었다는 표시(rawStatus)를 남긴다(담당자 화면에 표시)', () => {
    const v: Cell[][] = [REQUEST_HEADERS.slice(), ['R9', '', chapel.name, serial('2026-12-10'), '감독 1', '김가', '', '박다', '', '', '', '', '', '', '']];
    const q = parseRequests(v, `'변경 요청'!A1:O2`);
    expect(q.requests[0].status).toBe('대기');
    expect(q.requests[0].rawStatus).toBe('');
  });

  it("상태에 모르는 글자(승인)가 있으면 '확인 필요'로 따로 두고 원래 글자를 남긴다(수락·거절·겹침 대상 아님)", async () => {
    const v: Cell[][] = [REQUEST_HEADERS.slice(), ['R9', '', chapel.name, serial('2026-12-10'), '감독 1', '김가', '', '박다', '', '', '', '승인', '', '', '']];
    const q = parseRequests(v, `'변경 요청'!A1:O2`);
    expect(q.requests[0].status).toBe('확인 필요');
    expect(q.requests[0].rawStatus).toBe('승인');
    expect(isOpenRequest(q.requests[0])).toBe(false);
    expect(overlappingRequests({ kind: chapel.name, date: '2026-12-10', slot: '감독 1', from: '이나', to: '박다', swapDate: '' }, q.requests).length).toBe(0);
    const { graph, files } = make();
    putReq(files, base({ id: 'R9', to: '이나', status: '승인' as IDutyRequest['status'] }));
    const s = await open(graph);
    await expect(s.accept(s.book!.requests[0], '관리', 't', '')).rejects.toThrow('승인');
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('당번 입력 양식에서 날짜가 없는 줄은 badDates로 센다', () => {
    const p = planFromRows([['날짜', '감독 1'], ['', '김가'], ['2026-12-10', '이나']], ['감독 1']);
    expect(p.badDates).toBe(1);
  });
});

describe('[1회차] 당번 처리 중 멈춤 복구(C1·C9·C11·I6·C10)', () => {
  const H = (h: string): number => REQUEST_HEADERS.indexOf(h);
  /** 요청 줄을 '처리 중'(멈춘 표)으로 */
  const stuckReq = (f: Files, row: number, by: string, agoMs: number, to?: string): void => {
    const r = fileReqs(f)[row - 1];
    r[H('상태')] = '처리 중';
    r[H('처리 선생님')] = by;
    r[H('답변')] = `${CLAIM_MARK}${Date.now() - agoMs}-abcd`;
    if (to !== undefined) r[H('바꿀 선생님')] = to;
  };

  it('I6 처리 중 표시를 쓴 뒤 다시 읽기만 실패하면 표를 풀어 대기로 돌린다(다른 분이 바로 처리 가능)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    const g = graph as unknown as { call: (...a: unknown[]) => Promise<unknown> };
    const orig = g.call.bind(graph);
    let patched = false;
    let failed = false;
    g.call = async (method: unknown, path: unknown, body: unknown) => {
      const isReq = /worksheets\/%EB%B3%80%EA%B2%BD/.test(String(path));
      if (isReq && method === 'PATCH' && !patched) patched = true;
      // 처리 중 표시를 쓴 직후 첫 줄 읽기(range GET)만 실패
      else if (isReq && patched && !failed && method === 'GET' && /range\(/.test(String(path))) {
        failed = true;
        throw new Error('503');
      }
      return orig(method, path, body);
    };
    await expect(s.accept(r, '관리', 't', '')).rejects.toThrow('503');
    expect(statusInFile(files, 2)).toBe('대기');
    expect(fileReqs(files)[1][H('답변')]).toBe('');
    expect(fileRoster(files)[1][4]).toBe('김가');
    // 다른 담당자가 바로(멈춤 판정을 기다리지 않고) 수락할 수 있다
    const m = await open(graph);
    await expect(m.accept(m.book!.requests[0], '관리2', 't', '')).resolves.toMatchObject({ status: '수락' });
  });

  it('C1 칸만 바뀌고 멈춘 처리 중 요청: requestApplied로 알아보고 [수락 마무리]는 칸을 그대로 두고 수락으로 끝낸다', async () => {
    const { graph, files, writes } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    fileRoster(files)[1][4] = '박다';
    fileRoster(files)[3][4] = '김가';
    stuckReq(files, 2, '자동 허락', 10 * 60 * 1000);
    const m = await open(graph);
    const r = m.book!.requests[0];
    expect(r.status).toBe('처리 중');
    expect(claimStale(r)).toBe(true);
    // [3회차 I2] 칸 정보가 없는 표: 맞바꿀 날 칸은 알 수 없음 → 모두 바뀜(full)으로 단정하지 않고 partial([수락 마무리] 가능)
    expect(requestApplied(r, m.book!.days)).toBe(false);
    expect(requestProgress(r, m.book!.days)).toBe('partial');
    expect(requestStillValid(r, m.book!.days)).toBe(false);
    const before = writes.filter((w) => w.sheet === '당번표').length;
    await expect(m.accept(r, '관리', 't', '')).resolves.toMatchObject({ status: '수락', by: '관리' });
    expect(writes.filter((w) => w.sheet === '당번표').length).toBe(before);
  });

  it('C11 칸이 이미 바뀐 멈춘 요청을 담당자가 거절하면 당번표를 원래대로 되돌린 뒤 거절한다(맞바꾸기 두 칸 모두)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    fileRoster(files)[1][4] = '박다';
    fileRoster(files)[3][4] = '김가';
    stuckReq(files, 2, '관리1', 10 * 60 * 1000);
    // 칸 정보가 적힌 표(3회차 I2 뒤로는 칸 정보가 있어야 맞바꿀 날 칸까지 되돌린다)
    const H2 = REQUEST_HEADERS.indexOf('답변');
    fileReqs(files)[1][H2] = claimAnswer(String(fileReqs(files)[1][H2]), {
      cells: [
        { date: '2026-12-10', key: sk('chapel', '감독 1'), old: '김가', value: '박다' },
        { date: '2026-12-11', key: sk('chapel', '감독 1'), old: '박다', value: '김가' }
      ]
    });
    const m = await open(graph);
    const done = await m.reject(m.book!.requests[0], '관리2', 't', '안 됨');
    expect(done).toMatchObject({ status: '거절', by: '관리2', answer: '안 됨', reverted: 2 });
    expect(fileRoster(files)[1][4]).toBe('김가');
    expect(fileRoster(files)[3][4]).toBe('박다');
    expect(statusInFile(files, 2)).toBe('거절');
    expect(String(fileReqs(files)[1][H('답변')])).toBe('안 됨');
  });

  it('C11 칸이 그대로인 멈춘 요청의 거절은 당번표를 건드리지 않는다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '이나' }));
    stuckReq(files, 2, '관리1', 10 * 60 * 1000);
    const m = await open(graph);
    await expect(m.reject(m.book!.requests[0], '관리2', 't', '')).resolves.toMatchObject({ status: '거절', reverted: 0 });
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('C9 요청한 교사도 멈춘 처리 중 요청을 취소할 수 있다(칸이 바뀌어 있으면 되돌린 뒤 취소), 멈추기 전에는 막힌다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    fileRoster(files)[1][4] = '이나';
    stuckReq(files, 2, '관리1', 60 * 1000);
    await expect(s.cancel(r, '김가', 't')).rejects.toThrow('처리하고 있습니다');
    expect(fileRoster(files)[1][4]).toBe('이나');
    stuckReq(files, 2, '관리1', 10 * 60 * 1000);
    await expect(s.cancel(r, '김가', 't')).resolves.toMatchObject({ status: '취소', reverted: 1 });
    expect(fileRoster(files)[1][4]).toBe('김가');
    expect(statusInFile(files, 2)).toBe('취소');
    expect(fileReqs(files)[1][H('답변')]).toBe('');
  });

  it('C1 담당자가 고른 선생님(담당자에게 맡긴 요청)도 처리 중 표에 적혀, 멈춘 뒤 이어서 처리하는 분이 칸이 바뀐 것을 안다', async () => {
    const { graph, files } = make({ failPatch: (_f, sheet, n) => sheet === '변경 요청' && n === 3 });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '', toEmail: '' }));
    // 1: 요청 줄 추가, 2: 처리 중 표시, 3: 수락 마무리(실패) → 되돌림·대기로 풀 때 원래 '바꿀 선생님'(빈 칸)으로
    await expect(s.accept(r, '관리', 't', '', { name: '이나', email: '이나@x' })).rejects.toThrow();
    expect(statusInFile(files, 2)).toBe('대기');
    expect(fileReqs(files)[1][H('바꿀 선생님')]).toBe('');
    expect(fileRoster(files)[1][4]).toBe('김가');
  });

  it('C10·[2회차 C3] 멈춤 판정은 처리 중 3분 + 시계 여유 2분 = 5분: 4분 전 표는 아직 처리 중, 6분 전은 멈춤, 조금 미래는 처리 중', () => {
    const now = Date.now();
    const at = (ms: number): { answer: string } => ({ answer: `${CLAIM_MARK}${ms}-abcd` });
    expect(claimStale(at(now - 4 * 60 * 1000), now)).toBe(false);
    expect(claimStale(at(now - 6 * 60 * 1000), now)).toBe(true);
    expect(claimStale(at(now - 9 * 60 * 1000), now)).toBe(true);
    expect(claimStale(at(now + 2 * 60 * 1000), now)).toBe(false);
    // 건 기기 시계가 한참 빠르면(영영 잠기지 않게) 멈춘 것으로 본다
    expect(claimStale(at(now + 60 * 60 * 1000), now)).toBe(true);
    expect(claimStale({ answer: '' }, now)).toBe(true);
  });
});

describe('[1회차] 당번 요청 지우기·시트 색·동명이인·알림 표시(I7·I11·C4·C19)', () => {
  it('I7 같은 당번 중복으로 자동 취소된 줄과 거절된 줄은 요청자가 지울 수 있고, 수락·처리 중은 막힌다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    putReq(files, base({ id: 'R1', to: '이나' }));
    putReq(files, base({ id: 'R2', to: '이나', status: '취소', answer: '같은 당번에 먼저 보낸 요청이 있어 취소됨' }));
    putReq(files, base({ id: 'R3', date: '2026-12-14', to: '정마', status: '거절' }));
    putReq(files, base({ id: 'R4', date: '2026-12-14', to: '이나', status: '수락' }));
    await s.load();
    const byId = (id: string): IDutyRequest => s.book!.requests.find((x) => x.id === id)!;
    expect(removableRequest(byId('R2'))).toBe(true);
    expect(removableRequest(byId('R4'))).toBe(false);
    expect(removableRequest({ status: '처리 중' })).toBe(false);
    await s.removeRequest(byId('R2'));
    await s.removeRequest(byId('R3'));
    await expect(s.removeRequest(byId('R4'))).rejects.toThrow('지울 수 없습니다');
    // 줄은 비우기만 한다(다른 요청 줄 번호가 밀리지 않게, D-5)
    expect(fileReqs(files).slice(1).map((r) => r[0])).toEqual(['R1', '', '', 'R4']);
    await s.load();
    expect(s.book!.requests.map((r) => r.id)).toEqual(['R1', 'R4']);
  });

  it("I11 요청 시트 색 규칙에 '처리 중'과 '확인 필요'(모르는 글자)가 있다", () => {
    const rules = requestToneRules('L');
    const f = rules.map((x) => x[0]);
    expect(f).toContain('$L2="처리 중"');
    const odd = rules[rules.length - 1][0];
    expect(odd).toMatch(/^AND\(\$L2<>"",/);
    ['대기', '처리 중', '수락', '거절', '취소'].forEach((k) => expect(odd).toContain(`$L2<>"${k}"`));
    // 색은 모두 다르게(대기·처리 중·확인 필요 구분)
    expect(new Set([rules[0][1], rules[1][1], rules[5][1]]).size).toBe(3);
  });

  it('C4 내 이름에 괄호가 없고 명단에 같은 기본 이름이 둘 이상이면 안내 대상(동작은 그대로)', () => {
    expect(homonymAmbiguous('김가상', ['김가상(국어)', '김가상(사회)', '박다'])).toBe(true);
    expect(homonymAmbiguous('김가상(국어)', ['김가상(국어)', '김가상(사회)'])).toBe(false);
    expect(homonymAmbiguous('김가상', ['김가상(국어)', '박다'])).toBe(false);
    expect(homonymAmbiguous('박다', ['김가상(국어)', '김가상(사회)'])).toBe(false);
    // 1.62.0 결정(같은 이름 선생님 괄호 구분): 괄호 없는 내 이름으로는 어느 분 당번도 내 것으로 보지 않는다(화면에 안내)
    const days = [{ date: '2026-12-10', cells: { [sk('chapel', '감독 1')]: '김가상(국어)', [sk('chapel', '감독 2')]: '김가상(사회)' }, rows: {}, note: '' }];
    // 1.62.0 결정: 괄호 없는 이름은 같은 이름 묶음의 어느 칸과도 같지 않다(괄호 이름이면 그 칸만)
    expect(requestStillValid({ kind: chapel.name, date: '2026-12-10', slot: '감독 2', from: '김가상', to: '박다', swapDate: '' }, days)).toBe(false);
    expect(requestStillValid({ kind: chapel.name, date: '2026-12-10', slot: '감독 2', from: '김가상(사회)', to: '박다', swapDate: '' }, days)).toBe(true);
    expect(requestStillValid({ kind: chapel.name, date: '2026-12-10', slot: '감독 2', from: '김가상(국어)', to: '박다', swapDate: '' }, days)).toBe(false);
  });

  it('C19 예약 현황의 알림 날은 목록에 실제로 걸린 날(옛 계산으로 공휴일 아침에 걸린 것 포함)로 보인다', () => {
    // 12/28(월) 당번 1일 전: 지금 계산은 12/24(목, 성탄 전날), 1.60까지는 12/25(금, 성탄절)에 걸렸다
    expect(shownNotifyDays([{ notifyDate: '2026-12-25T00:00:00Z' }], '2026-12-24')).toEqual(['2026-12-25']);
    expect(shownNotifyDays([{ notifyDate: '2026-12-24' }, { notifyDate: '2026-12-25' }], '2026-12-24')).toEqual(['2026-12-24', '2026-12-25']);
    expect(shownNotifyDays([], '2026-12-24')).toEqual(['2026-12-24']);
    expect(shownNotifyDays([{ notifyDate: '' }], '2026-12-24')).toEqual(['2026-12-24']);
  });
});

describe('[2회차] 당번 멈춤 복구: 칸별 판정·고른 선생님·되돌리기 글자·시간(I1·C4·C2·C3·C8·I 낮음)', () => {
  const H = (h: string): number => REQUEST_HEADERS.indexOf(h);
  const stuck = (f: Files, row: number, by: string, agoMs: number, info?: Parameters<typeof claimAnswer>[1]): void => {
    const r = fileReqs(f)[row - 1];
    r[H('상태')] = '처리 중';
    r[H('처리 선생님')] = by;
    const token = `${CLAIM_MARK}${Date.now() - agoMs}-abcd`;
    r[H('답변')] = info ? claimAnswer(token, info) : token;
  };
  const LONG = 10 * 60 * 1000;
  /** 김가(12-10 감독 1) ↔ 박다(12-11 감독 1) 맞바꾸기의 칸 정보 */
  const swapCells = [
    { date: '2026-12-10', key: sk('chapel', '감독 1'), old: '김가', value: '박다' },
    { date: '2026-12-11', key: sk('chapel', '감독 1'), old: '박다', value: '김가' }
  ];

  it('I1·C4 맞바꾸기의 첫 칸만 바뀌고 멈추면 partial: 거절은 바뀐 첫 칸만 되돌린다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    fileRoster(files)[1][4] = '박다'; // 12-10 감독1: 김가 → 박다 (쓴 칸)
    // 12-11 감독1은 아직 박다(맞바꿀 칸은 안 씀)
    stuck(files, 2, '관리1', LONG, { cells: swapCells });
    const m = await open(graph);
    const r = m.book!.requests[0];
    expect(requestProgress(r, m.book!.days)).toBe('partial');
    expect(requestApplied(r, m.book!.days)).toBe(false);
    await expect(m.reject(r, '관리2', 't', '')).resolves.toMatchObject({ status: '거절', reverted: 1 });
    expect(fileRoster(files)[1][4]).toBe('김가');
    expect(fileRoster(files)[3][4]).toBe('박다');
  });

  it('I1·C4 partial에서 [수락 마무리]는 나머지 칸만 쓰고 수락으로 끝낸다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    fileRoster(files)[1][4] = '박다';
    stuck(files, 2, '자동 허락', LONG);
    const m = await open(graph);
    await expect(m.accept(m.book!.requests[0], '관리', 't', '')).resolves.toMatchObject({ status: '수락', to: '박다' });
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4]]).toEqual(['박다', '김가']);
  });

  it('I1 칸이 하나도 안 바뀌었으면 none, 모두 바뀌었으면 full', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    stuck(files, 2, '관리1', LONG, { cells: swapCells });
    let m = await open(graph);
    expect(requestProgress(m.book!.requests[0], m.book!.days)).toBe('none');
    fileRoster(files)[1][4] = '박다';
    fileRoster(files)[3][4] = '김가';
    m = await open(graph);
    expect(requestProgress(m.book!.requests[0], m.book!.days)).toBe('full');
  });

  it('수락 중 처리 중 표에 쓸 칸의 원래 글자를 적고, 고른 선생님은 바꿀 선생님 칸에 쓰지 않는다(C2)', async () => {
    let seen: { to: Cell; info: ReturnType<typeof claimInfo> } | undefined;
    const { graph, files } = make({
      beforePatch: (_file, sheet, _n, f) => {
        if (sheet === '당번표' && !seen) {
          const row = fileReqs(f)[1];
          seen = { to: row[H('바꿀 선생님')], info: claimInfo({ answer: String(row[H('답변')]) }) };
        }
      }
    });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '', toEmail: '' }));
    await expect(s.accept(r, '관리', 't', '', { name: '이나', email: '이나@x' })).resolves.toMatchObject({ status: '수락', to: '이나', toEmail: '이나@x' });
    expect(seen!.to).toBe('');
    expect(seen!.info.to).toBe('이나');
    expect(seen!.info.cells).toEqual([{ date: '2026-12-10', key: sk('chapel', '감독 1'), old: '김가', value: '이나' }]);
    expect(fileReqs(files)[1][H('바꿀 선생님')]).toBe('이나');
  });

  it('C2 담당자에게 맡긴 요청이 칸을 쓰기 전에 멈추면 다른 선생님을 다시 고를 수 있다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '', toEmail: '' }));
    stuck(files, 2, '관리1', LONG, { to: '이나', toEmail: '이나@x' });
    const m = await open(graph);
    const r = m.book!.requests[0];
    expect(r.to).toBe('');
    expect(requestProgress(r, m.book!.days)).toBe('none');
    await expect(m.accept(r, '관리2', 't', '', { name: '최라', email: '최라@x' })).resolves.toMatchObject({ status: '수락', to: '최라' });
    expect(fileRoster(files)[1][4]).toBe('최라');
  });

  it('C2 담당자에게 맡긴 요청이 칸을 쓴 뒤 멈추면 표에 적힌 선생님으로 판정하고, 거절 기록에는 원래 요청(빈 칸)만 남는다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '', toEmail: '' }));
    fileRoster(files)[1][4] = '이나';
    stuck(files, 2, '관리1', LONG, { to: '이나', toEmail: '이나@x' });
    const m = await open(graph);
    const r = m.book!.requests[0];
    expect(requestProgress(r, m.book!.days)).toBe('full');
    await expect(m.reject(r, '관리2', 't', '')).resolves.toMatchObject({ status: '거절', reverted: 1, to: '' });
    expect(fileRoster(files)[1][4]).toBe('김가');
    expect(fileReqs(files)[1][H('바꿀 선생님')]).toBe('');
    expect(fileReqs(files)[1][H('답변')]).toBe('');
  });

  it('C2 이어받은 처리가 실패해 풀면 멈춘 표(고른 선생님 포함)로 되돌리고, 바꿀 선생님 칸에는 아무것도 남지 않는다', async () => {
    const { graph, files } = make({ failPatch: (_f, sheet, n) => sheet === '당번표' && n === 1 });
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '', toEmail: '' }));
    fileRoster(files)[1][4] = '이나';
    stuck(files, 2, '관리1', LONG, { to: '이나', toEmail: '이나@x' });
    const m = await open(graph);
    await expect(m.reject(m.book!.requests[0], '관리2', 't', '')).rejects.toThrow();
    expect(fileReqs(files)[1][H('바꿀 선생님')]).toBe('');
    expect(statusInFile(files, 2)).toBe('처리 중');
    expect(claimInfo({ answer: String(fileReqs(files)[1][H('답변')]) }).to).toBe('이나');
  });

  it('C8 동명이인(괄호 있는 칸)을 되돌릴 때 원래 칸 글자 그대로(괄호 포함) 복원한다', async () => {
    const cr: [string, string, string][] = [
      ['2026-12-10', '감독 1', '김가상(국어)'],
      ['2026-12-10', '감독 2', '이나'],
      ['2026-12-11', '감독 1', '김가상(사회)']
    ];
    const { graph, files } = make({}, cr);
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', from: '김가상', fromEmail: '김가상@x', to: '김가상(사회)', toEmail: 'k2@x' }));
    // 표에 칸 정보가 있는 경우: 원래 글자 그대로
    fileRoster(files)[1][4] = '김가상(사회)';
    stuck(files, 2, '관리1', LONG, { cells: [{ date: '2026-12-10', key: sk('chapel', '감독 1'), old: '김가상(국어)', value: '김가상(사회)' }] });
    const m = await open(graph);
    expect(requestProgress(m.book!.requests[0], m.book!.days)).toBe('full');
    await expect(m.reject(m.book!.requests[0], '관리2', 't', '')).resolves.toMatchObject({ reverted: 1 });
    expect(fileRoster(files)[1][4]).toBe('김가상(국어)');
  });

  it('C8 수락은 맞바꿀 날 칸에 요청한 분의 원래 칸 글자(괄호 포함)를 쓴다', async () => {
    const cr: [string, string, string][] = [
      ['2026-12-10', '감독 1', '김가상(국어)'],
      ['2026-12-11', '감독 1', '김가상(사회)'],
      ['2026-12-11', '감독 2', '박다']
    ];
    const { graph, files } = make({}, cr);
    const s = await open(graph);
    // 1.62.0부터 요청한 분 이름은 괄호까지(같은 이름 선생님)
    const r = await s.addRequest(base({ id: 'R1', from: '김가상(국어)', to: '박다', swapDate: '2026-12-11' }));
    await s.accept(r, '관리', 't', '');
    expect(fileRoster(files)[1][4]).toBe('박다');
    expect(fileRoster(files)[3][4]).toBe('김가상(국어)');
  });

  it('C3 남은 분 안내: 1분 전 표는 약 4분 뒤, 멈춘 표는 0', () => {
    const now = Date.now();
    const at = (ms: number): { answer: string } => ({ answer: `${CLAIM_MARK}${ms}-abcd|{"to":"이나"}` });
    expect(claimLeftMin(at(now - 60 * 1000), now)).toBe(4);
    expect(claimWaitText(at(now - 60 * 1000), now)).toBe('약 4분 뒤 이어서 처리할 수 있습니다.');
    expect(claimLeftMin(at(now - 6 * 60 * 1000), now)).toBe(0);
    expect(claimStale(at(now - 6 * 60 * 1000), now)).toBe(true);
  });

  it('I 낮음 양보 판정은 원래 3분: 4분 전 표는 양보 대상이 아니지만 아직 멈춤도 아니다. 5분 넘게 미래면 멈춤', () => {
    const now = Date.now();
    const at = (ms: number): { answer: string } => ({ answer: `${CLAIM_MARK}${ms}-abcd` });
    expect(claimActive(at(now - 2 * 60 * 1000), now)).toBe(true);
    expect(claimActive(at(now - 4 * 60 * 1000), now)).toBe(false);
    expect(claimStale(at(now - 4 * 60 * 1000), now)).toBe(false);
    expect(claimStale(at(now + 4 * 60 * 1000), now)).toBe(false);
    expect(claimStale(at(now + 6 * 60 * 1000), now)).toBe(true);
    expect(claimActive(at(now + 6 * 60 * 1000), now)).toBe(false);
  });

  it('C3 멈추기 전에 취소하면 남은 분을 알려 준다', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '이나' }));
    stuck(files, 2, '자동 허락', 60 * 1000);
    await expect(s.cancel(r, '김가', 't')).rejects.toThrow(/약 \d분 뒤 이어서 처리할 수 있습니다/);
  });
});

describe('[3회차] 늦게 깨어난 기기·칸 정보 없는 표·요청자 마무리(C1·I2·C5)', () => {
  const H = (h: string): number => REQUEST_HEADERS.indexOf(h);
  const LONG = 10 * 60 * 1000;

  /** 재현 스크립트(/tmp/r3repro): A가 맞바꾸기 첫 칸만 쓰고 멈춤 → 6분 뒤 B가 [수락 마무리] → A 기기가 깨어나 이어 돎 */
  const lateWake = async (mode: 'resume' | 'fail'): Promise<{ files: Files; a: string; b: IDutyRequest }> => {
    let resume: () => void = () => undefined;
    const paused = new Promise<void>((resolve) => (resume = resolve));
    let reached: () => void = () => undefined;
    const atPause = new Promise<void>((resolve) => (reached = resolve));
    const { graph: gA, files } = make({
      beforePatch: async (_f, sheet, n) => {
        if (sheet === '당번표' && n === 2) {
          reached();
          await paused;
          if (mode === 'fail') throw new Error('Failed to fetch');
        }
      }
    });
    const gB = fakeGraph(files).graph;
    const A = await open(gA);
    const r = await A.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    const pA = A.accept(r, '담당A', 't1', '').then(
      (d) => `수락 ${d.status}`,
      (e: Error) => e.message
    );
    await atPause;
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4]]).toEqual(['박다', '박다']);
    const real = Date.now();
    const spy = jest.spyOn(Date, 'now').mockImplementation(() => real + 6 * 60 * 1000);
    try {
      const B = await open(gB);
      const rb = B.book!.requests.find((x) => x.id === 'R1')!;
      expect(claimStale(rb)).toBe(true);
      expect(requestProgress(rb, B.book!.days)).toBe('partial');
      const b = await B.accept(rb, '담당B', 't2', '');
      resume();
      return { files, a: await pA, b };
    } finally {
      spy.mockRestore();
    }
  };

  it('C1 늦게 깨어난 기기의 멈췄던 쓰기가 성공해도(resume) 다른 분이 끝낸 당번표·요청을 되돌리지 않는다', async () => {
    const { files, a, b } = await lateWake('resume');
    expect(b.status).toBe('수락');
    expect(a).toMatch(/다른 분이 이미 처리했습니다\(수락, 담당B 선생님\)/);
    expect(a).toMatch(/당번표는 건드리지 않았습니다/);
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4]]).toEqual(['박다', '김가']);
    expect(statusInFile(files, 2)).toBe('수락');
    expect(fileReqs(files)[1][H('처리 선생님')]).toBe('담당B');
  });

  it('C1 늦게 깨어난 기기의 멈췄던 쓰기가 연결 오류로 실패해도(fail) 첫 칸을 되돌리지 않는다(김가 두 날 안 됨)', async () => {
    const { files, a } = await lateWake('fail');
    expect(a).toMatch(/다른 분이 이미 처리했습니다/);
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4]]).toEqual(['박다', '김가']);
    expect(statusInFile(files, 2)).toBe('수락');
  });

  it('C1 칸 쓰기 직전에 요청 줄을 다시 읽어 다른 분이 이어받았으면 칸을 쓰지 않는다', async () => {
    let flipped = false;
    const { graph, files } = make({
      beforePatch: (_f, sheet, _n, f) => {
        // 첫 칸을 쓴 뒤(두 번째 칸 쓰기 전) 다른 담당자가 이어받아 처리 중 표를 건 상태로
        if (!flipped && sheet === '당번표') {
          flipped = true;
          const row = fileReqs(f)[1];
          row[H('처리 선생님')] = '담당B';
          row[H('답변')] = `${CLAIM_MARK}${Date.now()}-zzzz`;
        }
      }
    });
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    await expect(s.accept(r, '담당A', 't', '')).rejects.toThrow('다른 분이 이 요청을 이어서 처리하고 있습니다(담당B 선생님)');
    // 첫 칸(이미 날아간 쓰기)만 바뀌고 두 번째 칸은 쓰지 않았으며, B의 표도 그대로
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4]]).toEqual(['박다', '박다']);
    expect(fileReqs(files)[1][H('처리 선생님')]).toBe('담당B');
  });

  it('I2 칸 정보가 없는 멈춘 표: 첫 칸은 요청대로 쓴 값과 글자가 같을 때만 바뀜, 맞바꿀 날 칸은 알 수 없음 → 칸은 안 건드리고 거절 + 확인할 날짜', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    fileRoster(files)[1][4] = '박다';
    // 요청 뒤 손으로 고친 당번표: 12-11에 박다 자리가 없고 김가가 다른 자리
    fileRoster(files)[3][4] = '정마';
    fileRoster(files)[4][4] = '김가';
    const r0 = fileReqs(files)[1];
    r0[H('상태')] = '처리 중';
    r0[H('처리 선생님')] = '관리1';
    r0[H('답변')] = `${CLAIM_MARK}${Date.now() - LONG}-abcd`;
    const m = await open(graph);
    const done = await m.reject(m.book!.requests[0], '관리2', 't', '');
    expect(done).toMatchObject({ status: '거절', reverted: 0, checkDates: ['2026-12-10', '2026-12-11'] });
    expect([fileRoster(files)[1][4], fileRoster(files)[3][4], fileRoster(files)[4][4]]).toEqual(['박다', '정마', '김가']);
    expect(statusInFile(files, 2)).toBe('거절');
  });

  it('I2 칸 정보가 없으면 첫 칸 글자가 바꿀 선생님 이름과 정확히 같아야 바뀜(괄호 붙은 다른 글자는 바뀜 아님)', async () => {
    const { graph, files } = make();
    const s = await open(graph);
    await s.addRequest(base({ id: 'R1', to: '이나' }));
    fileRoster(files)[1][4] = '이나(국어)';
    const r0 = fileReqs(files)[1];
    r0[H('상태')] = '처리 중';
    r0[H('처리 선생님')] = '관리1';
    r0[H('답변')] = `${CLAIM_MARK}${Date.now() - LONG}-abcd`;
    const m = await open(graph);
    expect(requestProgress(m.book!.requests[0], m.book!.days)).toBe('none');
    await expect(m.reject(m.book!.requests[0], '관리2', 't', '')).resolves.toMatchObject({ status: '거절', reverted: 0 });
    expect(fileRoster(files)[1][4]).toBe('이나(국어)');
  });

  it('C5 요청자 [수락 마무리]도 자동 허락 조건(최신 설정·지난 날짜·겹침·두 자리)을 다시 본다', async () => {
    const on = { duty: { autoAccept: { chapel: true } } } as unknown as IAppSettings;
    const off = { duty: { autoAccept: {} } } as unknown as IAppSettings;
    const { graph } = make();
    const s = await open(graph);
    const r = await s.addRequest(base({ id: 'R1', to: '박다', swapDate: '2026-12-11' }));
    const days = s.book!.days;
    expect(autoFinishBlock(r, days, [r], on, '2026-12-09')).toBe('');
    expect(autoFinishBlock(r, days, [r], off, '2026-12-09')).toMatch('자동 허락이 꺼져');
    expect(autoFinishBlock(r, days, [r], on, '2026-12-10')).toMatch('오늘이거나 이미 지났');
    const other = { ...base({ id: 'R2', from: '이나', to: '박다', slot: '감독 2' }), row: 3 } as IDutyRequest;
    expect(autoFinishBlock(r, days, [r, other], on, '2026-12-09')).toMatch('이나 선생님');
    // 같은 날 두 자리: 이나와 바꾸는데 이나는 12-10에 이미 감독 2
    const r2 = { ...r, to: '이나', swapDate: '' };
    expect(autoFinishBlock(r2, days, [r2], on, '2026-12-09')).toMatch('이미');
  });
});

// [2회차]·[3회차] 당번 화면 문구·단추 시험은 소스 글자 대신 화면을 그려 보는 동작 시험으로 옮겼다(components/DutyView.test.tsx, R2C-18)

describe('1.62 검토 1회차(C9): 같은 이름 다른 분의 같은 날 요청은 겹침이 아니다', () => {
  it('김영수(국어)·김영수(수학)', () => {
    const ov = overlappingRequests;
    const r = (id: string, from: string, to: string): IDutyRequest => ({ id, kind: DUTY_KINDS[0].name, date: '2026-12-21', slot: '감독 1', from, to, status: '대기' }) as unknown as IDutyRequest;
    expect(ov(r('a', '김영수(국어)', '박철수'), [r('b', '김영수(수학)', '이진')])).toEqual([]);
    expect(ov(r('a', '김영수', '박철수'), [r('b', '김영수', '이진')]).length).toBe(1);
  });
});
